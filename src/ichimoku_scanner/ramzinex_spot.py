"""Read-only Ramzinex Spot full-universe daily scanner.

Public endpoints only. The chart history endpoint and 1D resolution are
probed by the manual live workflow; no private API, credentials, or orders.
"""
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

PUBLIC_API_HOST = "https://publicapi.ramzinex.com"
OFFICIAL_API_HOST = "https://ramzinex.com"
API_HOSTS = (PUBLIC_API_HOST, OFFICIAL_API_HOST)
API = f"{PUBLIC_API_HOST}/exchange/api/v1.0/exchange"
MARKETS_URL = f"{API}/pairs"
HISTORY_URL = f"{API}/chart/tv/history"
DAY = 86400
TARGET_CLOSED = 2000
MIN_CLOSED = 200
MAX_WORKERS = 2
ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "output"


def get_json(url: str, params: dict | None = None, retries: int = 2):
    """GET a public endpoint, falling back from the public API hostname to the
    exchange's official hostname when the CDN/API edge denies the request.
    Only the hostname changes; path, query, and read-only GET semantics remain.
    """
    parsed = urllib.parse.urlsplit(url)
    if parsed.netloc not in {"publicapi.ramzinex.com", "ramzinex.com", "www.ramzinex.com"}:
        raise ValueError(f"Refusing non-Ramzinex API host: {parsed.netloc}")
    query = urllib.parse.urlencode(params) if params else parsed.query
    path = urllib.parse.urlunsplit(("", "", parsed.path, query, ""))
    failures = []
    for host in API_HOSTS:
        candidate_url = host + path
        for attempt in range(retries):
            try:
                req = urllib.request.Request(
                    candidate_url,
                    headers={
                        "Accept": "application/json",
                        "User-Agent": "Mozilla/5.0 (compatible; MEVERD-Ramzinex-ReadOnly-Scanner/1.0)",
                        "Origin": "https://ramzinex.com",
                        "Referer": "https://ramzinex.com/",
                    },
                    method="GET",
                )
                with urllib.request.urlopen(req, timeout=30) as response:
                    payload = json.loads(response.read().decode("utf-8"))
                    if not isinstance(payload, (dict, list)):
                        raise RuntimeError("Ramzinex API returned an unexpected JSON root type")
                    return payload
            except Exception as exc:
                failures.append(f"{candidate_url}: {type(exc).__name__}: {exc}")
                # A host-level denial/not-found is unlikely to improve with a
                # retry; try the alternate official hostname immediately.
                if getattr(exc, "code", None) in (401, 403, 404):
                    break
                if attempt + 1 < retries:
                    time.sleep(min(2 ** attempt, 4))
    raise RuntimeError("Ramzinex public GET failed on all approved hosts: " + " | ".join(failures))


def _symbol(value) -> str:
    if isinstance(value, dict):
        value = value.get("en") or value.get("fa") or ""
    return str(value or "").strip().upper()


def _currency_symbol(pair: dict, side: str) -> str:
    direct = pair.get(f"{side}_currency_symbol")
    if direct:
        return _symbol(direct)
    currency = pair.get(f"{side}_currency")
    if isinstance(currency, dict):
        return _symbol(currency.get("symbol"))
    return ""


def extract_markets(payload) -> list[dict]:
    if not isinstance(payload, dict) or payload.get("status") not in (0, "0", None):
        raise RuntimeError("Ramzinex pairs endpoint returned an unsuccessful or unknown response")
    data = payload.get("data")
    if isinstance(data, dict):
        data = data.get("pairs") or data.get("results")
    if not isinstance(data, list):
        raise RuntimeError("Ramzinex pairs response has no market-pairs list")
    return [x for x in data if isinstance(x, dict)]


def market_pair_id(market: dict) -> str:
    value = market.get("pair_id", market.get("id"))
    return str(value).strip() if value is not None else ""


def market_base(market: dict) -> str:
    return _currency_symbol(market, "base")


def market_quote(market: dict) -> str:
    return _currency_symbol(market, "quote")


def market_chart_symbol(market: dict) -> str:
    settings = market.get("trading_chart_settings")
    if isinstance(settings, dict):
        value = settings.get("ramzinex")
        if value:
            return str(value).strip().upper()
    base, quote = market_base(market), market_quote(market)
    if base and quote:
        return f"{base}_{'IRR' if quote in {'IRR', 'IRT'} else quote}"
    return ""


def market_is_listed(market: dict) -> bool:
    # Ramzinex exposes an explicit temporary-suspension flag. If absent, keep
    # the API-listed market and disclose the status uncertainty in the report.
    return market.get("is_temporarily_suspended") is not True


def market_status_label(market: dict) -> str:
    if "is_temporarily_suspended" not in market:
        return "LISTED_STATUS_NOT_EXPOSED"
    return "SUSPENDED" if market.get("is_temporarily_suspended") is True else "NOT_SUSPENDED"


def parse_daily_rows(payload, now_s: int):
    if not isinstance(payload, dict):
        raise RuntimeError("Ramzinex chart history response is not an object")
    status = str(payload.get("s") or "").lower()
    if status == "no_data":
        return [], None, 0
    if status != "ok":
        raise RuntimeError(f"Ramzinex chart history status is not ok: {payload.get('errmsg') or status or 'missing status'}")
    arrays = [payload.get(k) for k in ("t", "o", "h", "l", "c")]
    if not all(isinstance(a, list) for a in arrays):
        raise RuntimeError("Ramzinex chart history response is missing OHLC arrays")
    n = min(len(a) for a in arrays)
    volumes = payload.get("v") if isinstance(payload.get("v"), list) else []
    by_time = {}
    for i in range(n):
        try:
            stamp = int(float(arrays[0][i]))
            o, high, low, close = (float(arrays[j][i]) for j in range(1, 5))
            volume = float(volumes[i]) if i < len(volumes) and volumes[i] is not None else 0.0
        except (TypeError, ValueError, OverflowError):
            continue
        if stamp < 0 or not all(math.isfinite(x) for x in (o, high, low, close, volume)):
            continue
        if min(o, high, low, close) <= 0 or high < max(o, close, low) or low > min(o, close, high):
            continue
        by_time[stamp] = [stamp, o, high, low, close, volume]
    rows = [by_time[t] for t in sorted(by_time)]
    closed = [r for r in rows if r[0] + DAY <= now_s]
    current = [r for r in rows if r[0] <= now_s < r[0] + DAY]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(rows)


def fetch_market_history(market: dict, now_s: int):
    pair_id = market_pair_id(market)
    base, quote = market_base(market), market_quote(market)
    chart_symbol = market_chart_symbol(market)
    if not pair_id or not base or not quote or not chart_symbol:
        raise RuntimeError(f"Invalid Ramzinex market metadata (pair_id/base/quote/chart symbol): {market!r}")
    start = now_s - (TARGET_CLOSED + 7) * DAY
    payload = get_json(
        HISTORY_URL,
        {"symbol": chart_symbol, "resolution": "1D", "from": start, "to": now_s},
    )
    closed, current, raw_count = parse_daily_rows(payload, now_s)
    common = {"pair_id": pair_id, "pair": f"{base}/{quote}", "chart_symbol": chart_symbol,
              "base": base, "quote": quote, "closed": len(closed), "raw": raw_count}
    if current is None:
        return {**common, "status": "NO_CURRENT_BAR", "result": None,
                "error": "Ramzinex 1D chart history did not return the currently forming daily candle; verify supported resolution and market chart symbol"}
    if len(closed) < MIN_CLOSED:
        return {**common, "status": "BELOW_MIN_HISTORY", "result": None,
                "error": f"Requires at least {MIN_CLOSED} closed daily candles"}
    bars = closed + [current]
    candles = [
        Candle(open_time=int(r[0]) * 1000, open=float(r[1]), high=float(r[2]),
               low=float(r[3]), close=float(r[4]), volume=float(r[5]),
               close_time=(int(r[0]) + DAY) * 1000 - 1)
        for r in bars
    ]
    result = analyze_symbol(f"{base}/{quote}", candles, min_wr=40.0, stats_n=100, fresh_bars=2)
    result["exchange"] = "Ramzinex Spot"
    return {**common, "status": result.get("data_status", "ERROR"),
            "result": result, "error": ""}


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


def build_report(all_markets, scan_markets, outcomes, now_s: int, output_path: Path):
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
    summary.append(["Metric", "Value"])
    metrics = [
        ["exchange", "Ramzinex Spot"], ["markets_endpoint", MARKETS_URL],
        ["history_endpoint", HISTORY_URL],
        ["scan_time_utc", datetime.fromtimestamp(now_s, timezone.utc).isoformat()],
        ["all_markets_returned_by_api", len(all_markets)],
        ["listed_markets_included_in_scan", len(scan_markets)],
        ["unique_base_assets_in_listed_markets", len({market_base(m) for m in scan_markets if market_base(m)})],
        ["pairs_with_history_and_current_bar_analyzed", len(analyzed)],
        ["pairs_warmup_only_200_to_202_closed_bars", len(warmup)],
        ["pairs_below_200_closed_bars", len(below)],
        ["pairs_without_current_daily_bar", len(no_current)],
        ["pairs_with_data_or_api_errors", len(errors)],
        ["pairs_not_yet_analyzed", len(scan_markets) - len(outcomes)],
        ["closed_daily_candles_target", TARGET_CLOSED], ["minimum_closed_daily_candles", MIN_CLOSED],
        ["total_historical_signal_events", signal_events], ["qualified_signal_rows", qualified],
        ["signal_categories", 28], ["timeframe", "1d"], ["win_rate_filter_percent", 40],
        ["freshness_closed_daily_bars", 2], ["api_keys_required", False],
        ["private_endpoints_used", False], ["orders_placed", False],
        ["market_status_note", "Only the explicit is_temporarily_suspended=true flag excludes a pair. If status is absent, the API-listed market is retained and labelled LISTED_STATUS_NOT_EXPOSED."],
        ["history_note", "The public chart endpoint is queried with TradingView resolution=1D. The live workflow must verify that this resolution returns daily OHLCV for the full requested range."],
    ]
    for row in metrics:
        summary.append(row)

    markets_ws = wb.create_sheet("Exchange_Market_List")
    markets_ws.append(["Pair_ID", "Ramzinex_Chart_Symbol", "Base_Asset", "Quote_Asset",
                       "Temporary_Suspension_Flag", "Reported_Status", "Included_In_Scan"])
    scan_ids = {market_pair_id(m) for m in scan_markets}
    for m in all_markets:
        markets_ws.append([market_pair_id(m), market_chart_symbol(m), market_base(m), market_quote(m),
                           m.get("is_temporarily_suspended", ""), market_status_label(m),
                           market_pair_id(m) in scan_ids])

    diag = wb.create_sheet("Scan_Diagnostics")
    diag.append(["Pair_ID", "Pair", "Chart_Symbol", "Base_Asset", "Quote_Asset", "Scan_Status",
                 "Closed_Daily_Bars", "Raw_Bars_Returned", "Signal_Events", "Qualified_Categories", "Error"])
    for x in outcomes:
        result = x.get("result") or {}
        diag.append([x["pair_id"], x["pair"], x["chart_symbol"], x["base"], x["quote"],
                     x["status"], x["closed"], x["raw"], result.get("total_signal_events", 0),
                     result.get("qualified_count", 0), x.get("error", "")])

    stats = wb.create_sheet("All_Category_Stats")
    stats.append(["Pair", "Pair_ID", "Category", "Direction", "All_Win_Rate_At_Signal_%",
                  "Closed_N", "Wins", "Losses", "Open", "Latest_Signal_Age_D1",
                  "Latest_Signal_State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified"])
    recent = wb.create_sheet("Recent_Signals")
    recent.append(["Pair", "Pair_ID", "Category", "Direction", "Bars_Ago", "Signal_Time_UTC",
                   "Entry", "Stop_Loss", "Take_Profit", "State", "All_Win_Rate_At_Signal_%",
                   "Closed_N", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified"])
    qualified_ws = wb.create_sheet("Qualified_Signals")
    qualified_ws.append(["Pair", "Pair_ID", "Base_Asset", "Quote_Asset", "Category", "Direction",
                         "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open", "Bars_Ago",
                         "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "State",
                         "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N"])
    details = wb.create_sheet("Signal_Details")
    details.append(["Pair", "Pair_ID", "Category", "Direction", "Signal_Time_UTC", "Bars_Ago",
                    "Entry_Time_UTC", "Entry", "Stop_Loss", "Take_Profit", "Result", "Traded", "RR"])
    for x in outcomes:
        result = x.get("result")
        if not result or x["status"] != "ANALYZED":
            continue
        for cat in result["categories"]:
            a, t, latest = cat["all_stats"], cat["traded_stats"], cat["latest_traded_signal"]
            age = latest["bars_ago"] if latest else ""
            state = latest["state"] if latest else ""
            stats.append([x["pair"], x["pair_id"], cat["category"], cat["direction"], a["win_rate"],
                          a["closed"], a["wins"], a["losses"], a["open"], age, state,
                          t["win_rate"], t["closed"], cat["qualified"]])
            if latest and latest["bars_ago"] <= 2:
                recent.append([x["pair"], x["pair_id"], cat["category"], cat["direction"],
                    latest["bars_ago"], datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    a["win_rate"], a["closed"], t["win_rate"], t["closed"], cat["qualified"]])
            if cat["qualified"] and latest:
                qualified_ws.append([x["pair"], x["pair_id"], x["base"], x["quote"], cat["category"],
                    cat["direction"], a["win_rate"], a["closed"], a["wins"], a["losses"], a["open"],
                    latest["bars_ago"], datetime.fromtimestamp(latest["signal_time"] / 1000, timezone.utc).isoformat(),
                    latest["entry"], latest["stop_loss"], latest["take_profit"], latest["state"],
                    t["win_rate"], t["closed"]])
        for sig in result["signals"]:
            details.append([x["pair"], x["pair_id"], sig["category"], sig["direction"],
                datetime.fromtimestamp(sig["signal_time"] / 1000, timezone.utc).isoformat(), sig["bars_ago"],
                datetime.fromtimestamp(sig["entry_time"] / 1000, timezone.utc).isoformat(),
                sig["entry"], sig["stop_loss"], sig["take_profit"],
                "TP" if sig["result"] == 1 else ("SL" if sig["result"] == -1 else "OPEN"),
                sig["traded"], sig["rr"]])

    for ws in wb.worksheets:
        style_sheet(ws)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def run():
    markets = extract_markets(get_json(MARKETS_URL))
    scan_markets = [m for m in markets if market_is_listed(m) and market_pair_id(m)]
    if not markets:
        raise RuntimeError("Ramzinex returned an empty market list")
    if not scan_markets:
        raise RuntimeError("Ramzinex returned no API-listed pairs eligible for the read-only scan")
    now_s = int(datetime.now(timezone.utc).timestamp())
    print(json.dumps({
        "stage": "market_universe_loaded", "all_markets_returned": len(markets),
        "markets_included_in_scan": len(scan_markets),
        "unique_base_assets": len({market_base(m) for m in scan_markets if market_base(m)}),
        "market_status_rule": "exclude only explicit is_temporarily_suspended=true",
        "history_resolution": "1D",
    }, ensure_ascii=False), flush=True)

    outcomes = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_market_history, m, now_s): m for m in scan_markets}
        for future in as_completed(futures):
            market = futures[future]
            pair = f"{market_base(market)}/{market_quote(market)}"
            try:
                outcomes.append(future.result())
            except Exception as exc:
                outcomes.append({"pair_id": market_pair_id(market), "pair": pair,
                    "chart_symbol": market_chart_symbol(market), "base": market_base(market),
                    "quote": market_quote(market), "status": "ERROR", "closed": 0, "raw": 0,
                    "result": None, "error": str(exc)})
            done = len(outcomes)
            if done == 1 or done % 10 == 0 or done == len(scan_markets):
                latest = outcomes[-1]
                print(json.dumps({"stage": "market_scan_progress", "completed": done,
                    "total": len(scan_markets), "last_pair": latest["pair"],
                    "last_status": latest["status"]}, ensure_ascii=False), flush=True)

    outcomes.sort(key=lambda x: (x["pair"], x["pair_id"]))
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = OUT / f"MEVERD_Ramzinex_Spot_Full_Universe_Scan_{stamp}.xlsx"
    build_report(markets, scan_markets, outcomes, now_s, output)
    summary = {"output": str(output), "all_markets_returned": len(markets),
        "markets_included_in_scan": len(scan_markets),
        "unique_base_assets": len({market_base(m) for m in scan_markets if market_base(m)}),
        "pairs_analyzed": sum(x["status"] == "ANALYZED" for x in outcomes),
        "warmup_only": sum(x["status"] == "WARMUP_ONLY" for x in outcomes),
        "below_min_history": sum(x["status"] == "BELOW_MIN_HISTORY" for x in outcomes),
        "no_current_bar": sum(x["status"] == "NO_CURRENT_BAR" for x in outcomes),
        "errors": sum(x["status"] == "ERROR" for x in outcomes),
        "qualified_signal_rows": sum(x["result"]["qualified_count"] for x in outcomes if x.get("result")),
        "api_keys_required": False, "private_endpoints_used": False, "orders_placed": False}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if summary["pairs_analyzed"] == 0:
        raise RuntimeError("No Ramzinex pair reached Ichimoku analysis; inspect Scan_Diagnostics")
    return summary


if __name__ == "__main__":
    run()
