"""Read-only full-universe Nobitex Spot daily Ichimoku scan."""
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

API = "https://apiv2.nobitex.ir"
STATS_URL = f"{API}/market/stats"
HISTORY_URL = f"{API}/market/udf/history"
DAY = 86400
TARGET_CLOSED = 2000
MIN_CLOSED = 200
MAX_WORKERS = 2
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
                headers={"Accept": "application/json", "User-Agent": "MEVERD-Nobitex-ReadOnly-Scanner/1.0"},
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
    """Convert the documented /market/stats mapping into explicit market rows."""
    if not isinstance(payload, dict) or payload.get("status") != "ok":
        raise RuntimeError("Nobitex /market/stats returned an unsuccessful or unknown response")
    stats = payload.get("stats")
    if not isinstance(stats, dict):
        raise RuntimeError("Nobitex market stats response has no stats mapping")
    rows = []
    for key, value in stats.items():
        if not isinstance(value, dict) or "-" not in str(key):
            continue  # Excludes the deprecated legacy "global" object.
        parts = str(key).strip().lower().split("-")
        if len(parts) != 2 or not all(parts):
            continue
        base, quote = parts
        # Nobitex chart symbols use IRT for the RLS quote currency.
        chart_quote = "IRT" if quote == "rls" else quote.upper()
        is_closed = value.get("isClosed")
        if is_closed is False or str(is_closed).lower() == "false":
            status = "OPEN"
        elif is_closed is True or str(is_closed).lower() == "true":
            status = "CLOSED"
        else:
            status = "STATUS_NOT_EXPOSED"
        rows.append({
            "symbol": base.upper() + chart_quote,
            "baseAsset": base.upper(),
            "quoteAsset": quote.upper(),
            "status": status,
            "stats": value,
            "source_key": str(key),
        })
    return rows



def market_key(market: dict) -> str:
    return str(market.get("symbol") or "").strip().upper()


def market_is_listed(market: dict) -> bool:
    # Only an explicit isClosed=false from the public market stats marks a market open.
    return market.get("status") == "OPEN"


def market_status_label(market: dict) -> str:
    return str(market.get("status") or "STATUS_NOT_EXPOSED")



def parse_daily_rows(payload, now_s: int):
    if not isinstance(payload, dict):
        raise RuntimeError("Nobitex UDF history response is not an object")
    if payload.get("s") != "ok":
            reason = (payload.get("errmsg") or payload.get("s")) if isinstance(payload, dict) else "invalid response"
        raise RuntimeError(f"Nobitex UDF history status is not ok: {reason}")
    arrays = [payload.get(k) for k in ("t", "o", "h", "l", "c")]
    if not all(isinstance(a, list) for a in arrays):
            raise RuntimeError("Nobitex UDF history page {} is missing OHLC arrays".format(page))
    n = min(len(a) for a in arrays)
    volumes = payload.get("v") if isinstance(payload.get("v"), list) else []
    by_time = {}
    for i in range(n):
        try:
            t = int(arrays[0][i])
            o, h, low, c = (float(arrays[j][i]) for j in range(1, 5))
            volume = float(volumes[i]) if i < len(volumes) and volumes[i] is not None else 0.0
        except (TypeError, ValueError, OverflowError):
            continue
        if not all(math.isfinite(x) for x in (o, h, low, c, volume)):
            continue
        if t < 0 or min(o, h, low, c) <= 0 or h < max(o, c, low) or low > min(o, c, h):
            continue
        by_time[t] = [t, o, h, low, c, volume]
    rows = [by_time[t] for t in sorted(by_time)]
    closed = [r for r in rows if r[0] + DAY <= now_s]
    current = [r for r in rows if r[0] <= now_s < r[0] + DAY]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(rows)


def fetch_all_history(pair: str, now_s: int):
    """Read up to 2,000 closed daily bars plus today's forming bar.

    Nobitex documents a maximum of 500 OHLC rows per page. Fetch pages
    sequentially, then deduplicate/sort by timestamp before classifying bars.
    """
    start = now_s - (TARGET_CLOSED + 10) * DAY
    combined = {"s": "ok", "t": [], "o": [], "h": [], "l": [], "c": [], "v": []}
    pages_read = 0
    for page in range(1, 7):
        payload = get_json(
            HISTORY_URL,
            {"symbol": pair, "resolution": "D", "from": start, "to": now_s, "page": page},
        )
        if isinstance(payload, dict) and payload.get("s") == "no_data":
            break
        if not isinstance(payload, dict) or payload.get("s") != "ok":
            reason = (payload.get("errmsg") or payload.get("s")) if isinstance(payload, dict) else "invalid response"
            raise RuntimeError("Nobitex UDF history page {} failed: {}".format(page, reason or "unknown response"))
        arrays = [payload.get(k) for k in ("t", "o", "h", "l", "c")]
        if not all(isinstance(a, list) for a in arrays):
            raise RuntimeError("Nobitex UDF history page {} failed: {}".format(page, reason or "unknown response"))
        for key in ("t", "o", "h", "l", "c"):
            combined[key].extend(payload[key])
        volumes = payload.get("v")
        if isinstance(volumes, list):
            combined["v"].extend(volumes)
        pages_read += 1
        if len(payload["t"]) < 500:
            break
    return combined, pages_read


def fetch_market_history(market: dict, now_s: int):
    pair = market_key(market)
    if not pair:
        raise RuntimeError("Nobitex market has an empty chart symbol")
    payload, pages_read = fetch_all_history(pair, now_s)
    closed, current, raw_count = parse_daily_rows(payload, now_s)
    base, quote = market.get("baseAsset", ""), market.get("quoteAsset", "")
    if current is None:
        return {"pair": pair, "base": base, "quote": quote, "status": "NO_CURRENT_BAR",
                "closed": len(closed), "raw": raw_count, "pages": pages_read, "result": None,
                "error": "UDF history did not return the currently forming daily candle"}
    if len(closed) < MIN_CLOSED:
        return {"pair": pair, "base": base, "quote": quote, "status": "BELOW_MIN_HISTORY",
                "closed": len(closed), "raw": raw_count, "pages": pages_read, "result": None,
                "error": f"Requires at least {MIN_CLOSED} closed daily candles"}
    bars = closed + [current]
    candles = [
        Candle(open_time=int(r[0]) * 1000, open=float(r[1]), high=float(r[2]),
               low=float(r[3]), close=float(r[4]), volume=float(r[5]),
               close_time=(int(r[0]) + DAY) * 1000 - 1)
        for r in bars
    ]
    result = analyze_symbol(pair, candles, min_wr=40.0, stats_n=100, fresh_bars=2)
    result["exchange"] = "Nobitex Spot"
    result["history_pages_read"] = pages_read
    return {"pair": pair, "base": base, "quote": quote,
            "status": result.get("data_status", "ERROR"), "closed": len(closed),
            "raw": raw_count, "pages": pages_read, "result": result, "error": ""}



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


def build_report(all_markets, scan_markets, outcomes, now_s, path):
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
    unique_bases = {str(m.get("baseAsset") or "").upper() for m in scan_markets if m.get("baseAsset")}
    metrics = [
        ["exchange", "Nobitex Spot"], ["markets_endpoint", STATS_URL],
        ["history_endpoint", HISTORY_URL],
        ["scan_time_utc", datetime.fromtimestamp(now_s, timezone.utc).isoformat()],
        ["all_markets_returned_by_api", len(all_markets)],
        ["listed_markets_included_in_scan", len(scan_markets)],
        ["unique_base_assets_in_listed_markets", len(unique_bases)],
        ["pairs_with_history_and_current_bar_analyzed", len(analyzed)],
        ["pairs_warmup_only_200_to_202_closed_bars", len(warmup)],
        ["pairs_below_200_closed_bars", len(below)],
        ["pairs_without_current_daily_bar", len(no_current)],
        ["pairs_with_data_or_api_errors", len(errors)],
        ["pairs_not_yet_analyzed", len(scan_markets) - len(outcomes)],
        ["closed_daily_candles_target", TARGET_CLOSED],
        ["minimum_closed_daily_candles", MIN_CLOSED],
        ["total_historical_signal_events", signal_events],
        ["qualified_signal_rows", qualified],
        ["signal_categories", 28], ["timeframe", "1d"],
        ["win_rate_filter_percent", 40], ["freshness_closed_daily_bars", 2],
        ["api_keys_required", False], ["private_endpoints_used", False],
        ["orders_placed", False],
        ["market_status_note", "Official /market/stats exposes isClosed per market. Only markets with isClosed=false are included as open; closed or missing-status markets are excluded from the scan."],
        ["history_note", "Only closed daily candles count toward the 200-bar minimum; the current forming daily candle is used only as next-bar OPEN reference."],
    ]
    summary.append(["Metric", "Value"])
    for row in metrics:
        summary.append(row)

    ws = wb.create_sheet("Exchange_Market_List")
    ws.append(["Nobitex_Symbol", "Base_Asset", "Quote_Asset", "Reported_Status", "Included_In_Scan", "Latest_Price", "24h_Source_Volume", "Created_At"])
    scan_keys = {market_key(m) for m in scan_markets}
    for m in all_markets:
        stats = m.get("stats") if isinstance(m.get("stats"), dict) else {}
        ws.append([market_key(m), m.get("baseAsset", ""), m.get("quoteAsset", ""),
                   market_status_label(m), market_key(m) in scan_keys,
                   stats.get("latest", ""), stats.get("volumeSrc", ""),
                   ""])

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
    all_markets = extract_markets(get_json(STATS_URL))
    scan_markets = [m for m in all_markets if market_is_listed(m)]
    if not all_markets:
        raise RuntimeError("Nobitex returned no parseable Spot market stats")
    if not scan_markets:
        raise RuntimeError("Nobitex returned no markets explicitly marked open (isClosed=false)")
    now_s = int(time.time())
    print(json.dumps({
        "stage": "market_universe_loaded",
        "all_market_pairs_returned": len(all_markets),
        "open_market_pairs": len(scan_markets),
        "closed_market_pairs": sum(m["status"] == "CLOSED" for m in all_markets),
        "status_not_exposed_pairs": sum(m["status"] == "STATUS_NOT_EXPOSED" for m in all_markets),
    }, ensure_ascii=False), flush=True)
    outcomes = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_market_history, m, now_s): m for m in scan_markets}
        for future in as_completed(futures):
            market = futures[future]
            pair = market_key(market)
            try:
                outcomes.append(future.result())
            except Exception as exc:
                outcomes.append({
                    "pair": pair, "base": market.get("baseAsset", ""), "quote": market.get("quoteAsset", ""),
                    "status": "ERROR", "closed": 0, "raw": 0, "pages": 0,
                    "result": None, "error": str(exc),
                })
            done = len(outcomes)
            if done == 1 or done % 10 == 0 or done == len(scan_markets):
                latest = outcomes[-1]
                print(json.dumps({
                    "stage": "market_scan_progress", "completed": done, "total": len(scan_markets),
                    "last_pair": latest["pair"], "last_status": latest["status"],
                    "history_pages": latest.get("pages", 0),
                }, ensure_ascii=False), flush=True)
    outcomes.sort(key=lambda x: x["pair"])
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = OUT / f"MEVERD_Nobitex_Spot_Full_Universe_Scan_{stamp}.xlsx"
    build_report(all_markets, scan_markets, outcomes, now_s, output)
    summary = {
        "output": str(output),
        "all_market_pairs_returned": len(all_markets),
        "open_market_pairs": len(scan_markets),
        "closed_market_pairs": sum(m["status"] == "CLOSED" for m in all_markets),
        "status_not_exposed_pairs": sum(m["status"] == "STATUS_NOT_EXPOSED" for m in all_markets),
        "unique_base_assets": len({m.get("baseAsset") for m in scan_markets if m.get("baseAsset")}),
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
        raise RuntimeError("No Nobitex Spot pair reached the Ichimoku analysis stage; inspect Scan_Diagnostics")
    return summary



if __name__ == "__main__":
    run()
