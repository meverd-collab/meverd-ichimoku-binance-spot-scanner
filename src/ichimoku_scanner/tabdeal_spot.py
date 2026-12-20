"""Read-only full-universe Tabdeal Spot daily Ichimoku scan."""
from __future__ import annotations

import json
import math
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .engine import Candle, analyze_symbol

API = "https://api1.tabdeal.org/r/api/v1"
CHART = "https://api-web.tabdeal.org/r/plots/history/"
DAY = 86400
TARGET_CLOSED = 2000
MIN_CLOSED = 200
MAX_WORKERS = 3
ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "output"


def get_json(url: str, params: dict | None = None, retries: int = 3):
    if params:
        url += "?" + urllib.parse.urlencode(params)
    last = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(
                url,
                headers={"Accept": "application/json", "User-Agent": "MEVERD-Tabdeal-ReadOnly-Scanner/1.0"},
            )
            with urllib.request.urlopen(req, timeout=30) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last = exc
            if attempt + 1 == retries:
                break
            time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"GET failed: {url}: {last}")


def extract_markets(payload):
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        rows = payload.get("symbols")
        if isinstance(rows, list):
            return rows
    raise RuntimeError("Tabdeal exchangeInfo response has an unknown schema")


def is_active_spot(market: dict) -> bool:
    return market.get("status") == "TRADING" and market.get("isSpotTradingAllowed") is True


def market_key(market: dict) -> str:
    return str(market.get("tabdealSymbol") or market.get("symbol") or "").upper()


def parse_daily_rows(payload, server_time_ms: int):
    if not isinstance(payload, dict) or not isinstance(payload.get("data"), list):
        raise RuntimeError("Tabdeal chart endpoint returned an unexpected response schema")
    by_time = {}
    for row in payload["data"]:
        if not isinstance(row, dict):
            continue
        try:
            t = int(row["time"])
            vals = [float(row[k]) for k in ("open", "high", "low", "close")]
            volume = float(row.get("volume") or 0)
        except (KeyError, TypeError, ValueError):
            continue
        if not all(math.isfinite(x) for x in vals + [volume]):
            continue
        o, h, low, c = vals
        if min(o, h, low, c) <= 0 or h < max(o, c, low) or low > min(o, c, h):
            continue
        if t < 0:
            continue
        by_time[t] = [t, o, h, low, c, volume]
    rows = [by_time[t] for t in sorted(by_time)]
    now_s = server_time_ms // 1000
    closed = [r for r in rows if r[0] + DAY <= now_s]
    current = [r for r in rows if r[0] + DAY > now_s and r[0] <= now_s]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(rows)


def read_existing_tabdeal_list():
    source = ROOT / "data/input/symbols_607.txt"
    symbols = []
    seen = set()
    for line in source.read_text(encoding="utf-8-sig").splitlines():
        value = line.strip().upper()
        if not value or value.startswith("#") or value in seen:
            continue
        seen.add(value)
        symbols.append(value)
    return symbols


def build_existing_list_mapping(symbols, active_markets):
    by_base = {}
    for market in active_markets:
        base = str(market.get("baseAsset") or "").upper()
        if base:
            by_base.setdefault(base, []).append(market_key(market))
    rows = []
    for symbol in symbols:
        pairs = sorted(set(by_base.get(symbol, [])))
        rows.append([symbol, "ACTIVE_MARKET_FOUND" if pairs else "NO_ACTIVE_MARKET",
                     len(pairs), "; ".join(pairs)])
    return rows


def fetch_market_history(market: dict, server_time_ms: int):
    pair = market_key(market)
    if not pair or "_" not in pair:
        raise RuntimeError(f"Invalid Tabdeal market symbol: {pair!r}")
    # Ask for a little more than 2,000 days so closed bars plus today's forming bar fit.
    end = server_time_ms // 1000
    start = end - (TARGET_CLOSED + 5) * DAY
    payload = get_json(
        CHART,
        {
            "symbol": pair,
            "resolution": "1D",
            "from": start,
            "to": end,
        },
    )
    closed, current, raw_count = parse_daily_rows(payload, server_time_ms)
    if current is None:
        return {
            "pair": pair, "base": market.get("baseAsset", ""), "quote": market.get("quoteAsset", ""),
            "status": "NO_CURRENT_BAR", "closed": len(closed), "raw": raw_count,
            "result": None, "error": "Chart feed did not return the currently forming daily candle",
        }
    if len(closed) < MIN_CLOSED:
        return {
            "pair": pair, "base": market.get("baseAsset", ""), "quote": market.get("quoteAsset", ""),
            "status": "BELOW_MIN_HISTORY", "closed": len(closed), "raw": raw_count,
            "result": None, "error": f"Requires at least {MIN_CLOSED} closed daily candles",
        }
    bars = closed + [current]
    candles = [
        Candle(
            open_time=int(r[0]) * 1000,
            open=float(r[1]), high=float(r[2]), low=float(r[3]),
            close=float(r[4]), volume=float(r[5]), close_time=(int(r[0]) + DAY) * 1000 - 1,
        )
        for r in bars
    ]
    result = analyze_symbol(pair, candles, min_wr=40.0, stats_n=100, fresh_bars=2)
    result["exchange"] = "Tabdeal Spot"
    status = result.get("data_status", "ERROR")
    return {
        "pair": pair, "base": market.get("baseAsset", ""), "quote": market.get("quoteAsset", ""),
        "status": status, "closed": len(closed), "raw": raw_count,
        "result": result, "error": "",
    }


def style(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 30
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = min(42, max(12, max((len(str(c.value)) if c.value is not None else 0) for c in col[:250]) + 2))
        ws.column_dimensions[letter].width = width


def build_report(all_markets, active_markets, outcomes, existing_symbols, server_time_ms, path):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    analyzed = [x for x in outcomes if x.get("result") and x["status"] == "ANALYZED"]
    warmup = [x for x in outcomes if x["status"] == "WARMUP_ONLY"]
    below = [x for x in outcomes if x["status"] == "BELOW_MIN_HISTORY"]
    no_current = [x for x in outcomes if x["status"] == "NO_CURRENT_BAR"]
    errors = [x for x in outcomes if x["status"] == "ERROR"]
    qualified = sum(x["result"]["qualified_count"] for x in analyzed)
    signal_events = sum(x["result"]["total_signal_events"] for x in analyzed)
    unique_bases = {str(m.get("baseAsset", "")).upper() for m in active_markets if m.get("baseAsset")}
    existing_mapping = build_existing_list_mapping(existing_symbols, active_markets)
    existing_found = sum(row[1] == "ACTIVE_MARKET_FOUND" for row in existing_mapping)
    existing_pairs = sum(row[2] for row in existing_mapping)
    existing_set = set(existing_symbols)
    metrics = [
        ["exchange", "Tabdeal Spot"],
        ["api_base", API],
        ["chart_endpoint", CHART],
        ["server_time_utc", datetime.fromtimestamp(server_time_ms / 1000, timezone.utc).isoformat()],
        ["all_exchange_markets_returned", len(all_markets)],
        ["active_spot_market_pairs", len(active_markets)],
        ["unique_base_assets_in_active_markets", len(unique_bases)],
        ["existing_user_tabdeal_list_unique_assets", len(existing_symbols)],
        ["existing_user_list_assets_found_in_active_tabdeal_markets", existing_found],
        ["existing_user_list_assets_without_active_tabdeal_market", len(existing_symbols) - existing_found],
        ["active_tabdeal_pairs_matching_existing_user_list", existing_pairs],
        ["pairs_with_history_and_current_bar_analyzed", len(analyzed)],
        ["pairs_warmup_only_200_to_202_closed_bars", len(warmup)],
        ["pairs_below_200_closed_bars", len(below)],
        ["pairs_without_current_daily_bar", len(no_current)],
        ["pairs_with_data_or_api_errors", len(errors)],
        ["pairs_not_yet_analyzed", len(active_markets) - len(outcomes)],
        ["closed_daily_candles_target", TARGET_CLOSED],
        ["minimum_closed_daily_candles", MIN_CLOSED],
        ["total_historical_signal_events", signal_events],
        ["qualified_signal_rows", qualified],
        ["signal_categories", 28],
        ["timeframe", "1d"],
        ["win_rate_filter_percent", 40],
        ["freshness_closed_daily_bars", 2],
        ["api_keys_required", False],
        ["private_endpoints_used", False],
        ["orders_placed", False],
        ["important_note", "Every active Tabdeal Spot pair is treated as a separate instrument; same base with different quotes is scanned separately."],
    ]
    summary.append(["Metric", "Value"])
    for row in metrics:
        summary.append(row)

    ws = wb.create_sheet("Exchange_Market_List")
    ws.append(["Tabdeal_Symbol", "Base_Asset", "Quote_Asset", "Status", "Spot_Trading_Allowed", "Included_In_Scan", "In_Existing_Tabdeal_List"])
    active_keys = {market_key(m) for m in active_markets}
    for m in all_markets:
        key = market_key(m)
        base = str(m.get("baseAsset") or "").upper()
        ws.append([key, base, m.get("quoteAsset", ""), m.get("status", ""),
                   m.get("isSpotTradingAllowed", False), key in active_keys, base in existing_set])

    input_ws = wb.create_sheet("Existing_Tabdeal_List")
    input_ws.append(["Existing_Input_Base", "Match_Status", "Active_Tabdeal_Pair_Count", "Active_Tabdeal_Pairs"])
    for row in existing_mapping:
        input_ws.append(row)

    diag = wb.create_sheet("Scan_Diagnostics")
    diag.append(["Pair", "Base_Asset", "Quote_Asset", "Scan_Status", "Closed_Daily_Bars", "Raw_Bars_Returned", "Signal_Events", "Qualified_Categories", "Error"])
    for x in outcomes:
        result = x.get("result") or {}
        diag.append([x["pair"], x["base"], x["quote"], x["status"], x["closed"], x["raw"],
                     result.get("total_signal_events", 0), result.get("qualified_count", 0), x.get("error", "")])

    stats = wb.create_sheet("All_Category_Stats")
    stats.append(["Pair", "Category", "Direction", "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open", "Latest_Signal_Age_D1", "Latest_Signal_State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified"])
    recent = wb.create_sheet("Recent_Signals")
    recent.append(["Pair", "Category", "Direction", "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "State", "All_Win_Rate_At_Signal_%", "Closed_N", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified"])
    qualified_ws = wb.create_sheet("Qualified_Signals")
    qualified_ws.append(["Pair", "Base_Asset", "Quote_Asset", "Category", "Direction", "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open", "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N"])
    details = wb.create_sheet("Signal_Details")
    details.append(["Pair", "Category", "Direction", "Signal_Time_UTC", "Bars_Ago", "Entry_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "Result", "Traded", "RR"])
    for x in outcomes:
        result = x.get("result")
        if not result or x["status"] != "ANALYZED":
            continue
        for cat in result["categories"]:
            a, t, latest = cat["all_stats"], cat["traded_stats"], cat["latest_traded_signal"]
            age = latest["bars_ago"] if latest else ""
            state = latest["state"] if latest else ""
            stats.append([x["pair"], cat["category"], cat["direction"], a["win_rate"], a["closed"], a["wins"], a["losses"], a["open"], age, state, t["win_rate"], t["closed"], cat["qualified"]])
            if latest and latest["bars_ago"] <= 2:
                recent.append([x["pair"], cat["category"], cat["direction"], latest["bars_ago"],
                    datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    a["win_rate"], a["closed"], t["win_rate"], t["closed"], cat["qualified"]])
            if cat["qualified"] and latest:
                qualified_ws.append([x["pair"], x["base"], x["quote"], cat["category"], cat["direction"],
                    a["win_rate"], a["closed"], a["wins"], a["losses"], a["open"], latest["bars_ago"],
                    datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    t["win_rate"], t["closed"]])
        for sig in result["signals"]:
            details.append([x["pair"], sig["category"], sig["direction"],
                datetime.fromtimestamp(sig["signal_time"] / 1000, timezone.utc).isoformat(),
                sig["bars_ago"], datetime.fromtimestamp(sig["entry_time"] / 1000, timezone.utc).isoformat(),
                sig["entry"], sig["stop_loss"], sig["take_profit"],
                "TP" if sig["result"] == 1 else ("SL" if sig["result"] == -1 else "OPEN"),
                sig["traded"], sig["rr"]])

    for sheet in wb.worksheets:
        style(sheet)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def run():
    markets = extract_markets(get_json(f"{API}/exchangeInfo"))
    active = [m for m in markets if is_active_spot(m)]
    if not markets:
        raise RuntimeError("Tabdeal returned an empty market list")
    if not active:
        raise RuntimeError("Tabdeal returned no active Spot-tradable markets")
    server_time_ms = int(get_json(f"{API}/time")["serverTime"])
    # Load the existing Tabdeal comparison universe before scanning; build_report requires it.
    existing_symbols = read_existing_tabdeal_list()
    print(json.dumps({
        "stage": "market_universe_loaded",
        "exchange_market_pairs": len(markets),
        "active_spot_pairs": len(active),
        "existing_input_unique_assets": len(existing_symbols),
    }, ensure_ascii=False), flush=True)
    outcomes = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_market_history, m, server_time_ms): m for m in active}
        for future in as_completed(futures):
            market = futures[future]
            pair = market_key(market)
            try:
                outcomes.append(future.result())
            except Exception as exc:
                outcomes.append({
                    "pair": pair, "base": market.get("baseAsset", ""), "quote": market.get("quoteAsset", ""),
                    "status": "ERROR", "closed": 0, "raw": 0, "result": None, "error": str(exc),
                })
            done = len(outcomes)
            if done == 1 or done % 10 == 0 or done == len(active):
                latest = outcomes[-1]
                print(json.dumps({
                    "stage": "market_scan_progress", "completed": done, "total": len(active),
                    "last_pair": latest["pair"], "last_status": latest["status"],
                }, ensure_ascii=False), flush=True)
    outcomes.sort(key=lambda x: x["pair"])
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = OUT / f"MEVERD_Tabdeal_Spot_Full_Universe_Scan_{stamp}.xlsx"
    build_report(markets, active, outcomes, existing_symbols, server_time_ms, output)
    summary = {
        "output": str(output), "all_exchange_markets": len(markets), "active_spot_pairs": len(active),
        "unique_base_assets": len({m.get("baseAsset") for m in active if m.get("baseAsset")}),
        "existing_user_tabdeal_list_unique_assets": len(existing_symbols),
        "existing_user_list_assets_found_in_active_tabdeal_markets": sum(r[1] == "ACTIVE_MARKET_FOUND" for r in build_existing_list_mapping(existing_symbols, active)),
        "active_tabdeal_pairs_matching_existing_user_list": sum(r[2] for r in build_existing_list_mapping(existing_symbols, active)),
        "pairs_analyzed": sum(x["status"] == "ANALYZED" for x in outcomes),
        "warmup_only": sum(x["status"] == "WARMUP_ONLY" for x in outcomes),
        "below_min_history": sum(x["status"] == "BELOW_MIN_HISTORY" for x in outcomes),
        "no_current_bar": sum(x["status"] == "NO_CURRENT_BAR" for x in outcomes),
        "errors": sum(x["status"] == "ERROR" for x in outcomes),
        "qualified_signal_rows": sum(x["result"]["qualified_count"] for x in outcomes if x.get("result")),
        "api_keys_required": False, "private_endpoints_used": False, "orders_placed": False,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if summary["pairs_analyzed"] == 0:
        raise RuntimeError("No Tabdeal Spot pair reached the Ichimoku analysis stage; inspect Scan_Diagnostics")
    return summary


if __name__ == "__main__":
    run()
