"""Read-only Bitpin Spot scanner using the shared, unchanged signal engine."""
from __future__ import annotations
import json, math, time, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from .engine import Candle, analyze_symbol

API = "https://api.bitpin.org/api/v1/mkt"
MARKETS_URL = f"{API}/markets/"
CANDLES_URL = f"{API}/candles/"
DAY = 86400
TARGET_CLOSED = 2000
MIN_CLOSED = 200
MAX_WORKERS = 3
ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "output"

def get_json(url: str, params: dict | None = None, retries: int = 3):
    if params:
        url += "?" + urllib.parse.urlencode(params)
    last_error = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"Accept":"application/json","User-Agent":"MEVERD-Bitpin-ReadOnly-Scanner/1.0"}, method="GET")
            with urllib.request.urlopen(req, timeout=30) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last_error = exc
            if attempt + 1 == retries:
                break
            time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"Bitpin public GET failed: {url}: {last_error}")

def extract_markets(payload):
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        for key in ("results", "data", "markets"):
            if isinstance(payload.get(key), list):
                return payload[key]
    raise RuntimeError("Bitpin markets endpoint returned an unknown response schema")

def market_symbol(market: dict) -> str:
    return str(market.get("symbol") or "").strip().upper()

def is_active_spot(market: dict) -> bool:
    return market.get("tradable") is True and market.get("suspended") is not True

def parse_candle_rows(payload, now_ms: int):
    if isinstance(payload, dict):
        for key in ("results", "data", "candles"):
            if isinstance(payload.get(key), list):
                payload = payload[key]
                break
    if not isinstance(payload, list):
        raise RuntimeError("Bitpin candles endpoint returned an unexpected response schema")
    by_time = {}
    for row in payload:
        try:
            if isinstance(row, dict):
                raw_time = row.get("time")
                if raw_time is None:
                    stamp_ms = int(float(row["ts"]) * 1000)
                else:
                    stamp = float(raw_time)
                    stamp_ms = int(stamp if stamp > 10_000_000_000 else stamp * 1000)
                values = [float(row[k]) for k in ("open","high","low","close")]
                volume = float(row.get("volume") or 0)
            elif isinstance(row, (list, tuple)) and len(row) >= 6:
                stamp = float(row[0])
                stamp_ms = int(stamp if stamp > 10_000_000_000 else stamp * 1000)
                values = [float(v) for v in row[1:5]]
                volume = float(row[5] or 0)
            else:
                continue
        except (KeyError, TypeError, ValueError, OverflowError):
            continue
        if stamp_ms < 0 or not all(math.isfinite(v) for v in values + [volume]):
            continue
        o, high, low, close = values
        if min(o, high, low, close) <= 0 or high < max(o, close, low) or low > min(o, close, high):
            continue
        by_time[stamp_ms] = [stamp_ms, o, high, low, close, volume]
    rows = [by_time[t] for t in sorted(by_time)]
    now_s = now_ms // 1000
    closed = [r for r in rows if r[0] // 1000 + DAY <= now_s]
    current = [r for r in rows if r[0] // 1000 <= now_s < r[0] // 1000 + DAY]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(rows)

def fetch_market_history(market: dict, now_ms: int):
    symbol = market_symbol(market)
    if not symbol or not market.get("base") or not market.get("quote"):
        raise RuntimeError(f"Invalid Bitpin market metadata: {market!r}")
    now_s = now_ms // 1000
    day_start = (now_s // DAY) * DAY
    params = {"symbol":symbol, "res":"1d", "from":day_start-(TARGET_CLOSED+5)*DAY, "to":now_s}
    payload = get_json(CANDLES_URL, params)
    closed, current, raw_count = parse_candle_rows(payload, now_ms)
    common = {"symbol":symbol,"base":str(market.get("base") or "").upper(),
              "quote":str(market.get("quote") or "").upper(),"closed":len(closed),"raw":raw_count}
    if current is None:
        return {**common,"status":"NO_CURRENT_BAR","result":None,
                "error":"Bitpin did not return the currently forming UTC daily candle"}
    if len(closed) < MIN_CLOSED:
        return {**common,"status":"BELOW_MIN_HISTORY","result":None,
                "error":f"Requires at least {MIN_CLOSED} closed daily candles"}
    bars = closed + [current]
    candles = [Candle(open_time=int(r[0]),open=float(r[1]),high=float(r[2]),low=float(r[3]),
                      close=float(r[4]),volume=float(r[5]),close_time=int(r[0])+DAY*1000-1)
               for r in bars]
    result = analyze_symbol(symbol,candles,min_wr=40.0,stats_n=100,fresh_bars=2)
    result["exchange"] = "Bitpin Spot"
    return {**common,"status":result.get("data_status","ERROR"),"result":result,"error":""}

def style_sheet(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True,color="FFFFFF")
        cell.fill = PatternFill("solid",fgColor="243B53")
        cell.alignment = Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[1].height = 30
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = min(42,max(12,max((len(str(c.value)) if c.value is not None else 0) for c in col[:250])+2))
        ws.column_dimensions[letter].width = width

def build_report(all_markets,active_markets,outcomes,scan_time_ms:int,output_path:Path):
    wb=Workbook()
    summary=wb.active
    summary.title="Summary"
    analyzed=[x for x in outcomes if x.get("result") and x["status"]=="ANALYZED"]
    warmup=[x for x in outcomes if x["status"]=="WARMUP_ONLY"]
    below=[x for x in outcomes if x["status"]=="BELOW_MIN_HISTORY"]
    no_current=[x for x in outcomes if x["status"]=="NO_CURRENT_BAR"]
    errors=[x for x in outcomes if x["status"]=="ERROR"]
    qualified_count=sum(x["result"]["qualified_count"] for x in analyzed)
    signal_events=sum(x["result"]["total_signal_events"] for x in analyzed)
    summary.append(["Metric","Value"])
    metrics=[
      ["exchange","Bitpin Spot"],["api_base","https://api.bitpin.org"],
      ["scan_time_utc",datetime.fromtimestamp(scan_time_ms/1000,timezone.utc).isoformat()],
      ["all_exchange_spot_markets_returned",len(all_markets)],["active_spot_market_pairs",len(active_markets)],
      ["unique_base_assets_in_active_markets",len({m.get("base") for m in active_markets if m.get("base")})],
      ["pairs_with_history_and_current_bar_analyzed",len(analyzed)],
      ["pairs_warmup_only_200_to_202_closed_bars",len(warmup)],["pairs_below_200_closed_bars",len(below)],
      ["pairs_without_current_daily_bar",len(no_current)],["pairs_with_data_or_api_errors",len(errors)],
      ["pairs_not_yet_analyzed",len(active_markets)-len(outcomes)],
      ["closed_daily_candles_target",TARGET_CLOSED],["minimum_closed_daily_candles",MIN_CLOSED],
      ["total_historical_signal_events",signal_events],["qualified_signal_rows",qualified_count],
      ["signal_categories",28],["timeframe","1d"],["win_rate_filter_percent",40],
      ["freshness_closed_daily_bars",2],["api_keys_required",False],["private_endpoints_used",False],
      ["orders_placed",False],["market_filter","tradable=true and suspended is not true"],
      ["strategy_engine","Shared ichimoku_scanner.engine.analyze_symbol; unchanged"],
      ["history_note","Up to 2,000 closed UTC daily candles plus the current forming daily candle."]]
    for row in metrics: summary.append(row)

    market_ws=wb.create_sheet("Exchange_Market_List")
    market_ws.append(["Bitpin_Symbol","Base_Asset","Quote_Asset","Tradable","Suspended","Included_In_Scan"])
    active_symbols={market_symbol(m) for m in active_markets}
    for m in all_markets:
        market_ws.append([market_symbol(m),m.get("base",""),m.get("quote",""),m.get("tradable",False),
                          m.get("suspended",False),market_symbol(m) in active_symbols])

    diag=wb.create_sheet("Scan_Diagnostics")
    diag.append(["Bitpin_Symbol","Base_Asset","Quote_Asset","Scan_Status","Closed_Daily_Bars",
                 "Raw_Bars_Returned","Signal_Events","Qualified_Categories","Error"])
    for x in outcomes:
        result=x.get("result") or {}
        diag.append([x["symbol"],x["base"],x["quote"],x["status"],x["closed"],x["raw"],
                     result.get("total_signal_events",0),result.get("qualified_count",0),x.get("error","")])

    stats=wb.create_sheet("All_Category_Stats")
    stats.append(["Bitpin_Symbol","Category","Direction","All_Win_Rate_At_Signal_%","Closed_N","Wins",
                  "Losses","Open","Latest_Signal_Age_D1","Latest_Signal_State",
                  "Traded_Win_Rate_At_Signal_%","Traded_Closed_N","Qualified"])
    recent=wb.create_sheet("Recent_Signals")
    recent.append(["Bitpin_Symbol","Category","Direction","Bars_Ago","Signal_Time_UTC","Entry",
                   "Stop_Loss","Take_Profit","State","All_Win_Rate_At_Signal_%","Closed_N",
                   "Traded_Win_Rate_At_Signal_%","Traded_Closed_N","Qualified"])
    qualified=wb.create_sheet("Qualified_Signals")
    qualified.append(["Bitpin_Symbol","Base_Asset","Quote_Asset","Category","Direction",
                      "All_Win_Rate_At_Signal_%","Closed_N","Wins","Losses","Open","Bars_Ago",
                      "Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State",
                      "Traded_Win_Rate_At_Signal_%","Traded_Closed_N"])
    details=wb.create_sheet("Signal_Details")
    details.append(["Bitpin_Symbol","Category","Direction","Signal_Time_UTC","Bars_Ago","Entry_Time_UTC",
                    "Entry","Stop_Loss","Take_Profit","Result","Traded","RR"])
    for x in outcomes:
        result=x.get("result")
        if not result or x["status"]!="ANALYZED": continue
        for cat in result["categories"]:
            a,t,latest=cat["all_stats"],cat["traded_stats"],cat["latest_traded_signal"]
            age=latest["bars_ago"] if latest else ""
            state=latest["state"] if latest else ""
            stats.append([x["symbol"],cat["category"],cat["direction"],a["win_rate"],a["closed"],
                          a["wins"],a["losses"],a["open"],age,state,t["win_rate"],t["closed"],cat["qualified"]])
            if latest and latest["bars_ago"]<=2:
                recent.append([x["symbol"],cat["category"],cat["direction"],latest["bars_ago"],
                  datetime.fromtimestamp(latest["signal_time"]/1000,timezone.utc).isoformat(),
                  latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],
                  a["win_rate"],a["closed"],t["win_rate"],t["closed"],cat["qualified"]])
            if cat["qualified"] and latest:
                qualified.append([x["symbol"],x["base"],x["quote"],cat["category"],cat["direction"],
                  a["win_rate"],a["closed"],a["wins"],a["losses"],a["open"],latest["bars_ago"],
                  datetime.fromtimestamp(latest["signal_time"]/1000,timezone.utc).isoformat(),
                  latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],
                  t["win_rate"],t["closed"]])
        for sig in result["signals"]:
            details.append([x["symbol"],sig["category"],sig["direction"],
              datetime.fromtimestamp(sig["signal_time"]/1000,timezone.utc).isoformat(),sig["bars_ago"],
              datetime.fromtimestamp(sig["entry_time"]/1000,timezone.utc).isoformat(),
              sig["entry"],sig["stop_loss"],sig["take_profit"],
              "TP" if sig["result"]==1 else ("SL" if sig["result"]==-1 else "OPEN"),sig["traded"],sig["rr"]])
    for ws in wb.worksheets: style_sheet(ws)
    output_path.parent.mkdir(parents=True,exist_ok=True)
    wb.save(output_path)

def run():
    all_markets=extract_markets(get_json(MARKETS_URL))
    if not all_markets: raise RuntimeError("Bitpin returned an empty Spot market list")
    active_markets=[m for m in all_markets if is_active_spot(m)]
    if not active_markets: raise RuntimeError("Bitpin returned no active/tradable Spot markets")
    now_ms=int(datetime.now(timezone.utc).timestamp()*1000)
    print(json.dumps({"stage":"market_universe_loaded","all_spot_market_pairs":len(all_markets),
      "active_spot_pairs":len(active_markets),"strategy_engine":"shared_unchanged",
      "live_data_mode":"public_read_only"},ensure_ascii=False),flush=True)
    outcomes=[]
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures={pool.submit(fetch_market_history,m,now_ms):m for m in active_markets}
        for future in as_completed(futures):
            market=futures[future]
            try: outcomes.append(future.result())
            except Exception as exc:
                outcomes.append({"symbol":market_symbol(market),"base":str(market.get("base") or "").upper(),
                  "quote":str(market.get("quote") or "").upper(),"status":"ERROR","closed":0,"raw":0,
                  "result":None,"error":str(exc)})
            done=len(outcomes)
            if done==1 or done%10==0 or done==len(active_markets):
                last=outcomes[-1]
                print(json.dumps({"stage":"market_scan_progress","completed":done,
                  "total":len(active_markets),"last_symbol":last["symbol"],
                  "last_status":last["status"]},ensure_ascii=False),flush=True)
    outcomes.sort(key=lambda x:x["symbol"])
    stamp=datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output=OUT/f"MEVERD_Bitpin_Spot_Full_Universe_Scan_{stamp}.xlsx"
    build_report(all_markets,active_markets,outcomes,now_ms,output)
    summary={"output":str(output),"all_spot_markets":len(all_markets),
      "active_spot_pairs":len(active_markets),
      "pairs_analyzed":sum(x["status"]=="ANALYZED" for x in outcomes),
      "warmup_only":sum(x["status"]=="WARMUP_ONLY" for x in outcomes),
      "below_min_history":sum(x["status"]=="BELOW_MIN_HISTORY" for x in outcomes),
      "no_current_bar":sum(x["status"]=="NO_CURRENT_BAR" for x in outcomes),
      "errors":sum(x["status"]=="ERROR" for x in outcomes),
      "qualified_signal_rows":sum(x["result"]["qualified_count"] for x in outcomes if x.get("result")),
      "api_keys_required":False,"private_endpoints_used":False,"orders_placed":False}
    print(json.dumps(summary,ensure_ascii=False,indent=2))
    if summary["pairs_analyzed"]==0:
        raise RuntimeError("No Bitpin Spot pair reached Ichimoku analysis; inspect Scan_Diagnostics")
    return summary

if __name__=="__main__":
    run()
