"""Experimental read-only Bit24 Spot 8-hour / 5,000-candle scanner."""
from __future__ import annotations

import json
import math
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .engine import Candle, analyze_symbol

API = "https://pro.bit24.cash/api/v3"
MARKETS_URL = f"{API}/markets"
CANDLES_URL = f"{API}/markets/ohclv"
BAR_SECONDS = 8 * 60 * 60
TARGET_CLOSED = 5000
CHUNK_BARS = 250
RESOLUTION_CANDIDATES = ("480", "8H", "8h", "480m", "480M")
MIN_CLOSED = 200
MAX_WORKERS = 2
PAGE_SIZE = 100
ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "output"
USER_AGENT = "MEVERD-Bit24-ReadOnly-Scanner/1.0"


def get_json(url: str, params: dict | None = None, retries: int = 3):
    if params:
        url += "?" + urllib.parse.urlencode(params)
    last_error = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(
                url,
                headers={"Accept": "application/json", "User-Agent": USER_AGENT},
                method="GET",
            )
            with urllib.request.urlopen(req, timeout=30) as response:
                payload = json.loads(response.read().decode("utf-8"))
                if isinstance(payload, dict) and payload.get("success") is False:
                    raise RuntimeError(payload.get("error") or "API success=false")
                return payload
        except urllib.error.HTTPError as exc:
            try:
                response_body = exc.read().decode("utf-8", errors="replace")[:1000]
            except Exception:
                response_body = "<response body unavailable>"
            last_error = RuntimeError(
                f"HTTP {exc.code} {exc.reason}; response={response_body!r}"
            )
            if attempt + 1 == retries:
                break
            time.sleep(min(2 ** attempt, 8))
        except Exception as exc:
            last_error = exc
            if attempt + 1 == retries:
                break
            time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"Bit24 public GET failed: {url}: {last_error}")


def unwrap_data(payload):
    if not isinstance(payload, dict):
        raise RuntimeError("Bit24 returned a non-object API response")
    if payload.get("success") is False:
        raise RuntimeError(payload.get("error") or "Bit24 API returned success=false")
    data = payload.get("data", payload)
    if not isinstance(data, dict):
        raise RuntimeError("Bit24 response data is not an object")
    return data


def extract_market_page(payload):
    data = unwrap_data(payload)
    rows = data.get("results")
    if not isinstance(rows, list):
        raise RuntimeError("Bit24 markets response has no results list")
    return data, rows


def extract_markets(getter=get_json):
    """Read every page of the public Pro market directory; never silently cap the universe."""
    first_payload = getter(MARKETS_URL, {"per_page": PAGE_SIZE, "page": 1})
    first, first_rows = extract_market_page(first_payload)
    last_page = int(first.get("last_page") or first.get("pagination", {}).get("lastPage") or 1)
    if last_page < 1 or last_page > 100:
        raise RuntimeError(f"Bit24 returned an implausible market page count: {last_page}")
    all_rows = list(first_rows)
    for page in range(2, last_page + 1):
        _, rows = extract_market_page(getter(MARKETS_URL, {"per_page": PAGE_SIZE, "page": page}))
        all_rows.extend(rows)
    expected = first.get("total_data")
    if expected is not None and int(expected) != len(all_rows):
        raise RuntimeError(
            f"Bit24 market pagination incomplete: API total_data={expected}, fetched={len(all_rows)}"
        )
    by_id = {}
    for market in all_rows:
        if not isinstance(market, dict):
            continue
        market_id = market.get("id")
        key = str(market_id) if market_id is not None else market_symbol(market)
        by_id[key] = market
    return list(by_id.values())


def market_parts(market: dict) -> tuple[str, str]:
    base = market.get("base_coin") if isinstance(market.get("base_coin"), dict) else {}
    quote = market.get("quote_coin") if isinstance(market.get("quote_coin"), dict) else {}
    base_symbol = str(base.get("symbol") or market.get("base_coin_symbol") or "").strip().upper()
    quote_symbol = str(quote.get("symbol") or market.get("quote_coin_symbol") or "").strip().upper()
    if not base_symbol or not quote_symbol:
        name = str(market.get("market_name") or "")
        if "/" in name:
            base_symbol, quote_symbol = [part.strip().upper() for part in name.split("/", 1)]
    return base_symbol, quote_symbol


def market_symbol(market: dict) -> str:
    base, quote = market_parts(market)
    return f"{base}_{quote}" if base and quote else str(market.get("market_name") or "").strip().upper().replace("/", "_")


def market_status(market: dict) -> str:
    """Bit24 market metadata exposes bot_order_status; margin status is deliberately not used."""
    status = market.get("bot_order_status")
    if isinstance(status, dict):
        index = status.get("index")
        name = str(status.get("name") or "").strip()
        if index == 1 or name == "فعال":
            return "ACTIVE"
        if index is not None or name:
            return "INACTIVE"
    for key in ("is_active", "active", "is_enabled"):
        if key in market:
            return "ACTIVE" if market[key] is True or str(market[key]).lower() in ("1", "true") else "INACTIVE"
    return "STATUS_NOT_EXPOSED"


def is_active_spot(market: dict) -> bool:
    return market_status(market) == "ACTIVE"


def parse_candle_rows(payload, now_s: int, bar_seconds: int = BAR_SECONDS):
    data = unwrap_data(payload)
    rows = data.get("results")
    if rows is None:
        rows = []
    if not isinstance(rows, list):
        raise RuntimeError("Bit24 OHLCV response results is not a list")
    by_time = {}
    for row in rows:
        if not isinstance(row, dict):
            continue
        try:
            stamp = int(float(row["t"]))
            values = [float(row[k]) for k in ("o", "h", "l", "c")]
            volume = float(row.get("v") or 0)
        except (KeyError, TypeError, ValueError, OverflowError):
            continue
        if stamp > 10_000_000_000:
            stamp //= 1000
        if stamp < 0 or not all(math.isfinite(v) for v in values + [volume]):
            continue
        open_, high, low, close = values
        if min(open_, high, low, close) <= 0 or high < max(open_, close, low) or low > min(open_, close, high):
            continue
        by_time[stamp] = [stamp, open_, high, low, close, volume]
    ordered = [by_time[t] for t in sorted(by_time)]
    closed = [row for row in ordered if row[0] + bar_seconds <= now_s]
    current = [row for row in ordered if row[0] <= now_s < row[0] + bar_seconds]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(ordered)


def probe_resolution(base: str, quote: str, now_s: int):
    """Select only a resolution whose returned timestamps prove 8-hour spacing."""
    end = (now_s // BAR_SECONDS) * BAR_SECONDS
    start = end - 4 * BAR_SECONDS
    failures = []
    for resolution in RESOLUTION_CANDIDATES:
        try:
            payload = get_json(CANDLES_URL, {
                "from_ts": start, "to_ts": end, "base_coin_symbol": base,
                "quote_coin_symbol": quote, "resolution": resolution,
            })
            data = unwrap_data(payload)
            rows = data.get("results") or []
            stamps = []
            for row in rows:
                stamp = int(float(row["t"]))
                if stamp > 10_000_000_000: stamp //= 1000
                stamps.append(stamp)
            diffs = {b-a for a,b in zip(sorted(set(stamps)), sorted(set(stamps))[1:])}
            if BAR_SECONDS in diffs:
                return resolution, {"resolution": resolution, "rows": len(stamps), "timestamp_diffs": sorted(diffs)}
            failures.append(f"{resolution}: returned {len(stamps)} rows, spacing={sorted(diffs)}")
        except Exception as exc:
            failures.append(f"{resolution}: {exc}")
    raise RuntimeError("No verified 8-hour resolution. " + " | ".join(failures))


def fetch_all_history(base: str, quote: str, now_s: int, resolution: str):
    """Fetch 5,000 closed 8-hour bars in bounded, overlapping-safe time chunks."""
    end = (now_s // BAR_SECONDS) * BAR_SECONDS
    start = end - (TARGET_CLOSED + 3) * BAR_SECONDS
    chunk_seconds = CHUNK_BARS * BAR_SECONDS
    combined = {}
    requests = 0
    range_start = start
    while range_start <= now_s:
        range_end = min(range_start + chunk_seconds - 1, now_s)
        payload = get_json(CANDLES_URL, {
            "from_ts": range_start, "to_ts": range_end,
            "base_coin_symbol": base, "quote_coin_symbol": quote,
            "resolution": resolution,
        })
        rows = unwrap_data(payload).get("results") or []
        if not isinstance(rows, list):
            raise RuntimeError(f"Bit24 OHLCV results is not a list for {base}/{quote}")
        requests += 1
        for row in rows:
            try:
                stamp = int(float(row["t"]))
                if stamp > 10_000_000_000: stamp //= 1000
                if start <= stamp <= now_s: combined[stamp] = row
            except (KeyError, TypeError, ValueError, OverflowError):
                continue
        range_start = range_end + 1
    return {"success": True, "data": {"results": list(combined.values())}}, requests


def fetch_market_history(market: dict, now_s: int, resolution: str):
    base, quote = market_parts(market)
    symbol = market_symbol(market)
    if not base or not quote:
        raise RuntimeError(f"Invalid Bit24 market metadata: {market!r}")
    payload, requests = fetch_all_history(base, quote, now_s, resolution)
    closed, current, raw_count = parse_candle_rows(payload, now_s, BAR_SECONDS)
    common = {
        "symbol": symbol, "base": base, "quote": quote,
        "closed": len(closed), "raw": raw_count, "history_requests": requests,
    }
    if current is None:
        return {
            **common, "status": "NO_CURRENT_BAR", "result": None,
            "error": "Bit24 did not return the currently forming UTC 8-hour candle",
        }
    if len(closed) < MIN_CLOSED:
        return {
            **common, "status": "BELOW_MIN_HISTORY", "result": None,
            "error": f"Requires at least {MIN_CLOSED} closed 8-hour candles",
        }
    bars = closed + [current]
    candles = [
        Candle(
            open_time=int(row[0]) * 1000,
            open=float(row[1]), high=float(row[2]), low=float(row[3]),
            close=float(row[4]), volume=float(row[5]),
            close_time=(int(row[0]) + BAR_SECONDS) * 1000 - 1,
        )
        for row in bars
    ]
    result = analyze_symbol(symbol, candles, min_wr=40.0, stats_n=100, fresh_bars=2, max_closed_bars=TARGET_CLOSED)
    result["exchange"] = "Bit24 Spot 8H"
    result["history_requests"] = requests
    return {
        **common, "status": result.get("data_status", "ERROR"),
        "result": result, "error": "",
    }


def style_sheet(ws):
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


def build_report(all_markets, active_markets, outcomes, scan_time_s: int, output_path: Path):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    analyzed = [x for x in outcomes if x.get("result") and x["status"] == "ANALYZED"]
    warmup = [x for x in outcomes if x["status"] == "WARMUP_ONLY"]
    below = [x for x in outcomes if x["status"] == "BELOW_MIN_HISTORY"]
    no_current = [x for x in outcomes if x["status"] == "NO_CURRENT_BAR"]
    errors = [x for x in outcomes if x["status"] == "ERROR"]
    qualified_count = sum(x["result"]["qualified_count"] for x in analyzed)
    signal_events = sum(x["result"]["total_signal_events"] for x in analyzed)
    summary.append(["Metric", "Value"])
    metrics = [
        ["exchange", "Bit24 Spot"],
        ["markets_endpoint", MARKETS_URL],
        ["history_endpoint", CANDLES_URL],
        ["scan_time_utc", datetime.fromtimestamp(scan_time_s, timezone.utc).isoformat()],
        ["all_exchange_spot_markets_returned", len(all_markets)],
        ["active_spot_market_pairs", len(active_markets)],
        ["unique_base_assets_in_active_markets", len({market_parts(m)[0] for m in active_markets if market_parts(m)[0]})],
        ["pairs_with_history_and_current_bar_analyzed", len(analyzed)],
        ["pairs_warmup_only_200_to_202_closed_bars", len(warmup)],
        ["pairs_below_200_closed_bars", len(below)],
        ["pairs_without_current_8-hour_bar", len(no_current)],
        ["pairs_with_data_or_api_errors", len(errors)],
        ["pairs_not_yet_analyzed", len(active_markets) - len(outcomes)],
        ["closed_8h_candles_target", TARGET_CLOSED],
        ["minimum_closed_8h_candles", MIN_CLOSED],
        ["total_historical_signal_events", signal_events],
        ["qualified_signal_rows", qualified_count],
        ["signal_categories", 28],
        ["timeframe", "8h"],
        ["win_rate_filter_percent", 40],
        ["freshness_closed_8h_bars", 2],
        ["api_keys_required", False],
        ["private_endpoints_used", False],
        ["orders_placed", False],
        ["active_market_rule", "bot_order_status.index=1 or name=فعال; margin status is not used"],
        ["strategy_engine", "Shared ichimoku_scanner.engine.analyze_symbol; unchanged"],
        ["history_note", "Up to 5,000 closed UTC 8-hour candles plus the current forming 8-hour candle; actual returned history is reported per pair."],
    ]
    for row in metrics:
        summary.append(row)

    market_ws = wb.create_sheet("Exchange_Market_List")
    market_ws.append([
        "Bit24_Symbol", "Base_Asset", "Quote_Asset", "Spot_Order_Status",
        "Market_ID", "Included_In_Scan", "Market_Name", "Last_Price",
    ])
    active_symbols = {market_symbol(m) for m in active_markets}
    for market in all_markets:
        base, quote = market_parts(market)
        market_ws.append([
            market_symbol(market), base, quote, market_status(market),
            market.get("id", ""), market_symbol(market) in active_symbols,
            market.get("market_name", ""), market.get("each_price", ""),
        ])

    diag = wb.create_sheet("Scan_Diagnostics")
    diag.append([
        "Bit24_Symbol", "Base_Asset", "Quote_Asset", "Scan_Status",
        "Closed_8H_Bars", "Raw_Bars_Returned", "History_GET_Requests",
        "Signal_Events", "Qualified_Categories", "Error",
    ])
    for item in outcomes:
        result = item.get("result") or {}
        diag.append([
            item["symbol"], item["base"], item["quote"], item["status"],
            item["closed"], item["raw"], item.get("history_requests", 0),
            result.get("total_signal_events", 0), result.get("qualified_count", 0),
            item.get("error", ""),
        ])

    stats = wb.create_sheet("All_Category_Stats")
    stats.append([
        "Bit24_Symbol", "Category", "Direction", "All_Win_Rate_At_Signal_%",
        "Closed_N", "Wins", "Losses", "Open", "Latest_Signal_Age_D1",
        "Latest_Signal_State", "Traded_Win_Rate_At_Signal_%",
        "Traded_Closed_N", "Qualified",
    ])
    recent = wb.create_sheet("Recent_Signals")
    recent.append([
        "Bit24_Symbol", "Category", "Direction", "Bars_Ago", "Signal_Time_UTC",
        "Entry", "Stop_Loss", "Take_Profit", "State", "All_Win_Rate_At_Signal_%",
        "Closed_N", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified",
    ])
    qualified = wb.create_sheet("Qualified_Signals")
    qualified.append([
        "Bit24_Symbol", "Base_Asset", "Quote_Asset", "Category", "Direction",
        "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open",
        "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit",
        "State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N",
    ])
    details = wb.create_sheet("Signal_Details")
    details.append([
        "Bit24_Symbol", "Category", "Direction", "Signal_Time_UTC", "Bars_Ago",
        "Entry_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "Result", "Traded", "RR",
    ])

    for item in outcomes:
        result = item.get("result")
        if not result or item["status"] != "ANALYZED":
            continue
        for category in result["categories"]:
            all_stats, traded_stats, latest = (
                category["all_stats"], category["traded_stats"], category["latest_traded_signal"]
            )
            age = latest["bars_ago"] if latest else ""
            state = latest["state"] if latest else ""
            stats.append([
                item["symbol"], category["category"], category["direction"],
                all_stats["win_rate"], all_stats["closed"], all_stats["wins"],
                all_stats["losses"], all_stats["open"], age, state,
                traded_stats["win_rate"], traded_stats["closed"], category["qualified"],
            ])
            if latest and latest["bars_ago"] <= 2:
                recent.append([
                    item["symbol"], category["category"], category["direction"],
                    latest["bars_ago"],
                    datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    all_stats["win_rate"], all_stats["closed"],
                    traded_stats["win_rate"], traded_stats["closed"], category["qualified"],
                ])
            if category["qualified"] and latest:
                qualified.append([
                    item["symbol"], item["base"], item["quote"], category["category"],
                    category["direction"], all_stats["win_rate"], all_stats["closed"],
                    all_stats["wins"], all_stats["losses"], all_stats["open"],
                    latest["bars_ago"],
                    datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    traded_stats["win_rate"], traded_stats["closed"],
                ])
        for signal in result["signals"]:
            details.append([
                item["symbol"], signal["category"], signal["direction"],
                datetime.fromtimestamp(signal["signal_time"] / 1000, timezone.utc).isoformat(),
                signal["bars_ago"],
                datetime.fromtimestamp(signal["entry_time"] / 1000, timezone.utc).isoformat(),
                signal["entry"], signal["stop_loss"], signal["take_profit"],
                "TP" if signal["result"] == 1 else ("SL" if signal["result"] == -1 else "OPEN"),
                signal["traded"], signal["rr"],
            ])

    for ws in wb.worksheets:
        style_sheet(ws)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def run(probe_only: bool = False):
    all_markets = extract_markets()
    if not all_markets:
        raise RuntimeError("Bit24 returned an empty Spot market list")
    active_markets = [market for market in all_markets if is_active_spot(market)]
    if not active_markets:
        raise RuntimeError("Bit24 returned no markets explicitly marked active for Spot orders")
    selected_markets = active_markets
    now_s = int(datetime.now(timezone.utc).timestamp())
    probe_market = next((m for m in active_markets if market_parts(m) == ("BTC", "IRT")), None)
    if probe_market is None:
        probe_market = next((m for m in active_markets if market_parts(m) == ("BTC", "USDT")), None)
    if probe_market is None:
        raise RuntimeError("No active BTC/IRT or BTC/USDT market is available for the 8-hour API probe")
    base_probe, quote_probe = market_parts(probe_market)
    resolution, probe_details = probe_resolution(base_probe, quote_probe, now_s)
    print(json.dumps({"stage":"8h_resolution_verified","probe_symbol":market_symbol(probe_market),**probe_details},ensure_ascii=False),flush=True)
    if probe_only:
        return {"probe_symbol":market_symbol(probe_market),"resolution":resolution,"probe":probe_details,"orders_placed":False}
    print(json.dumps({
        "stage": "market_universe_loaded",
        "all_spot_market_pairs": len(all_markets),
        "active_spot_pairs": len(active_markets),
        "pairs_selected_for_scan": len(selected_markets),
        "strategy_engine": "shared_unchanged",
        "live_data_mode": "public_read_only",
    }, ensure_ascii=False), flush=True)

    outcomes = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_market_history, market, now_s, resolution): market for market in selected_markets}
        for future in as_completed(futures):
            market = futures[future]
            base, quote = market_parts(market)
            try:
                outcomes.append(future.result())
            except Exception as exc:
                outcomes.append({
                    "symbol": market_symbol(market), "base": base, "quote": quote,
                    "status": "ERROR", "closed": 0, "raw": 0, "history_requests": 0,
                    "result": None, "error": str(exc),
                })
            done = len(outcomes)
            if done == 1 or done % 10 == 0 or done == len(selected_markets):
                last = outcomes[-1]
                print(json.dumps({
                    "stage": "market_scan_progress", "completed": done,
                    "total": len(active_markets), "last_symbol": last["symbol"],
                    "last_status": last["status"],
                }, ensure_ascii=False), flush=True)

    outcomes.sort(key=lambda item: item["symbol"])
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = OUT / f"MEVERD_Bit24_Spot_8H_5000_{stamp}.xlsx"
    build_report(all_markets, active_markets, outcomes, now_s, output)
    summary = {
        "output": str(output),
        "all_spot_markets": len(all_markets),
        "active_spot_pairs": len(active_markets),
        "pairs_selected_for_scan": len(selected_markets),
        "pairs_not_yet_analyzed": len(active_markets) - len(outcomes),
        "pairs_analyzed": sum(item["status"] == "ANALYZED" for item in outcomes),
        "timeframe": "8h", "resolution": resolution, "target_closed_candles": TARGET_CLOSED,
        "max_observed_closed_candles": max((item.get("closed",0) for item in outcomes), default=0),
        "warmup_only": sum(item["status"] == "WARMUP_ONLY" for item in outcomes),
        "below_min_history": sum(item["status"] == "BELOW_MIN_HISTORY" for item in outcomes),
        "no_current_bar": sum(item["status"] == "NO_CURRENT_BAR" for item in outcomes),
        "errors": sum(item["status"] == "ERROR" for item in outcomes),
        "qualified_signal_rows": sum(
            item["result"]["qualified_count"] for item in outcomes if item.get("result")
        ),
        "api_keys_required": False,
        "private_endpoints_used": False,
        "orders_placed": False,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if summary["pairs_analyzed"] == 0:
        raise RuntimeError("No Bit24 Spot pair reached Ichimoku analysis; inspect Scan_Diagnostics")
    return summary


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--probe-only", action="store_true")
    args = parser.parse_args()
    run(probe_only=args.probe_only)
