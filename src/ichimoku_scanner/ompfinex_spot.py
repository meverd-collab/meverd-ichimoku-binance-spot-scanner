"""Read-only full-universe OMPFinex Spot daily Ichimoku scan."""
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

API = "https://api.ompfinex.com"
MARKETS_URL = f"{API}/v2/market"
HISTORY_URL = f"{API}/v2/udf/real/history"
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
                headers={"Accept": "application/json", "User-Agent": "MEVERD-OMPFinex-ReadOnly-Scanner/1.0"},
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
    if not isinstance(payload, dict) or str(payload.get("status", "")).upper() != "OK":
        raise RuntimeError("OMPFinex /v2/market returned an unsuccessful or unknown response")
    markets = payload.get("data")
    if not isinstance(markets, list):
        raise RuntimeError("OMPFinex market response has no data list")
    rows = []
    for market in markets:
        if not isinstance(market, dict): continue
        base = str(market.get("baseCurrencyId") or "").strip().upper()
        quote = str(market.get("quoteCurrencyId") or "").strip().upper()
        symbol = str(market.get("symbol") or "").strip().upper()
        if not base or quote not in {"IRR", "USDT"} or not symbol: continue
        row = dict(market)
        row["baseAsset"], row["quoteAsset"] = base, quote
        row["chartSymbol"] = base + ("IRT" if quote == "IRR" else "USDT")
        rows.append(row)
    return rows


def market_key(market: dict) -> str:
    return str(market.get("symbol") or "").strip().upper()


def market_is_listed(market: dict) -> bool:
    return str(market.get("status") or "").upper() == "LISTED" and market.get("isVisible", True) is True


def market_status_label(market: dict) -> str:
    status = str(market.get("status") or "STATUS_NOT_EXPOSED").upper()
    return "LISTED_NOT_VISIBLE" if status == "LISTED" and market.get("isVisible") is False else status


def parse_daily_rows(payload, now_s: int):
    if not isinstance(payload, dict):
        raise RuntimeError("OMPFinex UDF history response is not an object")
    if payload.get("s") != "ok":
        reason = payload.get("errmsg") or payload.get("s") or "unknown UDF status"
        raise RuntimeError(f"OMPFinex UDF history status is not ok: {reason}")
    arrays = [payload.get(k) for k in ("t", "o", "h", "l", "c")]
    if not all(isinstance(a, list) for a in arrays):
        raise RuntimeError("OMPFinex UDF history response is missing OHLC arrays")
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


def fetch_all_history(chart_symbol: str, now_s: int):
    start = now_s - (TARGET_CLOSED + 10) * DAY
    payload = get_json(HISTORY_URL, {"symbol": chart_symbol, "resolution": "1D", "from": start, "to": now_s})
    if isinstance(payload, dict) and payload.get("s") == "no_data":
        return {"s": "ok", "t": [], "o": [], "h": [], "l": [], "c": [], "v": []}, 0
    if not isinstance(payload, dict) or payload.get("s") != "ok":
        reason = (payload.get("errmsg") or payload.get("s")) if isinstance(payload, dict) else "invalid response"
        raise RuntimeError(f"OMPFinex UDF history failed: {reason or 'unknown response'}")
    return payload, 1


def fetch_market_history(market: dict, now_s: int):
    pair, chart_symbol = market_key(market), str(market.get("chartSymbol") or "")
    if not pair or not chart_symbol: raise RuntimeError("OMPFinex market has an empty exchange or chart symbol")
    payload, requests_read = fetch_all_history(chart_symbol, now_s)
    closed, current, raw_count = parse_daily_rows(payload, now_s)
    # OMPFinex UDF IRT candles are in Toman; /v2/market quotes are in Rial.
    scale = 10.0 if market.get("quoteAsset") == "IRR" else 1.0
    def scaled(row):
        return [row[0], row[1]*scale, row[2]*scale, row[3]*scale, row[4]*scale, row[5]]
    closed = [scaled(row) for row in closed]
    current = scaled(current) if current is not None else None
    base, quote = market.get("baseAsset", ""), market.get("quoteAsset", "")
    entry_reference = "CURRENT_DAILY_BAR_OPEN"
    if current is None:
        # The UDF feed may expose only completed daily candles. Use the market
        # ticker snapshot as an explicitly labelled entry-price proxy; never
        # pretend it is the open of a forming daily candle.
        try:
            snapshot_price = float(market.get("price"))
        except (TypeError, ValueError, OverflowError):
            snapshot_price = 0.0
        if math.isfinite(snapshot_price) and snapshot_price > 0 and closed:
            synthetic_time = int(closed[-1][0]) + DAY
            current = [synthetic_time, snapshot_price, snapshot_price,
                       snapshot_price, snapshot_price, 0.0]
            entry_reference = "LIVE_MARKET_PRICE_SNAPSHOT"
        else:
            return {"pair":pair,"chart_symbol":chart_symbol,"base":base,"quote":quote,"status":"NO_CURRENT_BAR",
                    "closed":len(closed),"raw":raw_count,"pages":requests_read,"result":None,
                    "entry_reference":"UNAVAILABLE",
                    "error":"No forming daily candle and no valid positive market ticker price for an entry reference"}
    if len(closed) < MIN_CLOSED:
        return {"pair":pair,"chart_symbol":chart_symbol,"base":base,"quote":quote,"status":"BELOW_MIN_HISTORY",
                "closed":len(closed),"raw":raw_count,"pages":requests_read,"result":None,
                "error":f"Requires at least {MIN_CLOSED} closed daily candles"}
    candles = [Candle(open_time=int(r[0])*1000,open=float(r[1]),high=float(r[2]),low=float(r[3]),
                      close=float(r[4]),volume=float(r[5]),close_time=(int(r[0])+DAY)*1000-1)
               for r in closed+[current]]
    result = analyze_symbol(pair,candles,min_wr=40.0,stats_n=100,fresh_bars=2)
    result["exchange"] = "OMPFinex Spot"
    result["history_requests"] = requests_read
    result["entry_reference"] = entry_reference
    return {"pair":pair,"chart_symbol":chart_symbol,"base":base,"quote":quote,
            "status":result.get("data_status","ERROR"),"closed":len(closed),"raw":raw_count,
            "pages":requests_read,"result":result,"entry_reference":entry_reference,"error":""}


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
        ["exchange", "OMPFinex Spot"], ["markets_endpoint", MARKETS_URL],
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
        ["market_status_note", "Only status=LISTED markets are included; if isVisible is supplied, it must be true."],
        ["price_unit_note", "OMPFinex UDF IRT candles are scaled from Toman to Rial before analysis; USDT prices remain unchanged. Live ticker snapshot prices are used as-is in the market quote unit."],
        ["entry_reference_note", "If a forming daily candle is unavailable, the latest market ticker price is used only as a labelled live entry-price snapshot; it is not represented as the daily candle open."],
        ["history_note", "Up to 2,000 closed UTC daily candles plus the current forming candle are requested per market."],
    ]
    summary.append(["Metric", "Value"])
    for row in metrics:
        summary.append(row)

    ws = wb.create_sheet("Exchange_Market_List")
    ws.append(["OMPFinex_Symbol", "Chart_Symbol", "Base_Asset", "Quote_Asset", "Reported_Status", "Visible", "Included_In_Scan", "Last_Price_IRR_or_USDT", "24h_Volume"])
    scan_keys = {market_key(m) for m in scan_markets}
    for m in all_markets:
        ws.append([market_key(m), m.get("chartSymbol", ""), m.get("baseAsset", ""), m.get("quoteAsset", ""),
                   market_status_label(m), m.get("isVisible", ""), market_key(m) in scan_keys,
                   m.get("price", ""), m.get("volume24h", "")])

    diag = wb.create_sheet("Scan_Diagnostics")
    diag.append(["OMPFinex_Symbol", "Chart_Symbol", "Base_Asset", "Quote_Asset", "Scan_Status", "Closed_Daily_Bars", "Raw_Bars_Returned", "History_Requests", "Signal_Events", "Qualified_Categories", "Error"])
    for x in outcomes:
        result = x.get("result") or {}
        diag.append([x["pair"], x.get("chart_symbol", ""), x["base"], x["quote"], x["status"], x.get("entry_reference", result.get("entry_reference", "")), x["closed"], x["raw"], x.get("pages", 0),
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
    all_markets = extract_markets(get_json(MARKETS_URL))
    scan_markets = [m for m in all_markets if market_is_listed(m)]
    if not all_markets:
        raise RuntimeError("OMPFinex returned no parseable Spot market rows")
    if not scan_markets:
        raise RuntimeError("OMPFinex returned no markets explicitly marked LISTED")
    now_s = int(time.time())
    print(json.dumps({
        "stage": "market_universe_loaded",
        "all_market_pairs_returned": len(all_markets),
        "listed_market_pairs": len(scan_markets),
        "not_listed_market_pairs": sum(not market_is_listed(m) for m in all_markets),
        "status_not_exposed_pairs": sum(not m.get("status") for m in all_markets),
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
    output = OUT / f"MEVERD_OMPFinex_Spot_Full_Universe_Scan_{stamp}.xlsx"
    build_report(all_markets, scan_markets, outcomes, now_s, output)
    summary = {
        "output": str(output),
        "all_market_pairs_returned": len(all_markets),
        "listed_market_pairs": len(scan_markets),
        "not_listed_market_pairs": sum(not market_is_listed(m) for m in all_markets),
        "status_not_exposed_pairs": sum(not m.get("status") for m in all_markets),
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
        raise RuntimeError("No OMPFinex Spot pair reached the Ichimoku analysis stage; inspect Scan_Diagnostics")
    return summary



if __name__ == "__main__":
    run()
