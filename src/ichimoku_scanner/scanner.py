from __future__ import annotations
import argparse, json, os, sys, time, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from .engine import Candle, analyze_symbol

ROOT=Path(__file__).resolve().parents[2]
BASE_URL="https://data-api.binance.vision"
SYMBOL_FILE=ROOT/"data/input/symbols_607.txt"
OUT_DIR=ROOT/"output"

def http_json(path, params=None, retries=4):
    url=BASE_URL+path
    if params: url+="?"+urllib.parse.urlencode(params)
    last_error=None
    for attempt in range(retries):
        try:
            req=urllib.request.Request(url,headers={"User-Agent":"MEVERD-Ichimoku-Scanner/1.0"})
            with urllib.request.urlopen(req,timeout=25) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last_error=exc
            if attempt==retries-1: break
            time.sleep(min(2**attempt,12))
    raise RuntimeError(f"Binance request failed for {path}: {last_error}")

def read_bases():
    values=[]
    for line in SYMBOL_FILE.read_text(encoding="utf-8").splitlines():
        item=line.strip().upper()
        if item and not item.startswith("#"):
            values.append(item[:-4] if item.endswith("USDT") else item)
    if len(values)!=606 or len(set(values))!=606:
        raise RuntimeError(f"Expected 606 unique base assets; found {len(values)}")
    return values

def get_spot_map():
    info=http_json("/api/v3/exchangeInfo")
    mapping={}
    for item in info.get("symbols",[]):
        if (item.get("quoteAsset")=="USDT" and item.get("status")=="TRADING"
            and item.get("isSpotTradingAllowed",False)):
            mapping[item.get("baseAsset")]=item["symbol"]
    return mapping

def fetch_daily_1000_closed_plus_current(symbol, server_time):
    # Binance klines limit is capped at 1,000. Fetch the newest 1,000, then
    # one older candle so the final series is 1,000 closed bars + today's open bar.
    recent=http_json("/api/v3/klines",{"symbol":symbol,"interval":"1d","limit":1000})
    if not isinstance(recent,list) or len(recent)<999:
        raise RuntimeError(f"{symbol}: insufficient daily candles returned")
    oldest_open=int(recent[0][0])
    older=http_json("/api/v3/klines",{"symbol":symbol,"interval":"1d","endTime":oldest_open-1,"limit":1})
    raw=(older[-1:] if older else [])+recent
    raw.sort(key=lambda x:int(x[0]))
    unique=[]; seen=set()
    for row in raw:
        ts=int(row[0])
        if ts not in seen: unique.append(row); seen.add(ts)
    closed=[x for x in unique if int(x[6])<server_time]
    forming=[x for x in unique if int(x[6])>=server_time]
    if len(closed)<1000 or not forming:
        raise RuntimeError(f"{symbol}: need 1,000 closed daily bars and a current forming bar; got closed={len(closed)}, forming={len(forming)}")
    selected=closed[-1000:]+[forming[0]]
    if len(selected)!=1001:
        raise RuntimeError(f"{symbol}: internal candle selection error")
    candles=[Candle(open_time=int(x[0]),open=float(x[1]),high=float(x[2]),
                    low=float(x[3]),close=float(x[4]),volume=float(x[5]),
                    close_time=int(x[6])) for x in selected]
    return candles

def _safe_num(v):
    return "" if v is None else v

def _style_sheet(ws):
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="243B53")
        cell.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[1].height=30
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        width=min(42,max(12,max((len(str(c.value)) if c.value is not None else 0) for c in col[:250])+2))
        ws.column_dimensions[letter].width=width

def build_workbook(results, mapping_rows, summary, output_path):
    wb=Workbook()
    ws=wb.active; ws.title="Qualified_Signals"
    ws.append(["Symbol","Category","Direction","WR_ALL_%","Closed_N","Wins","Losses","Open","Signal_Age_D1","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","Traded_WR_%","Traded_Closed_N"])
    all_stats=[]; recent=[]; details=[]
    for result in results:
        if result.get("data_status")!="OK": continue
        bycat={x["category_index"]:x for x in result["categories"]}
        for stat in result["categories"]:
            a=stat["all_stats"]; t=stat["traded_stats"]; latest=stat["latest_traded_signal"]
            all_stats.append([result["symbol"],stat["category"],stat["direction"],_safe_num(a["win_rate"]),a["closed"],a["wins"],a["losses"],a["open"],latest["bars_ago"] if latest else "",datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat() if latest else "",latest["entry"] if latest else "",latest["stop_loss"] if latest else "",latest["take_profit"] if latest else "",latest["state"] if latest else "",_safe_num(t["win_rate"]),t["closed"]])
            if latest and latest["bars_ago"]<=2:
                recent.append([result["symbol"],stat["category"],stat["direction"],latest["bars_ago"],datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat(),latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],a["win_rate"],a["closed"],t["win_rate"],t["closed"],stat["qualified"]])
            if stat["qualified"]:
                ws.append([result["symbol"],stat["category"],stat["direction"],a["win_rate"],a["closed"],a["wins"],a["losses"],a["open"],latest["bars_ago"],datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat(),latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],t["win_rate"],t["closed"]])
        for sig in result["signals"]:
            details.append([sig["symbol"],sig["category"],sig["direction"],sig["signal_index"],datetime.fromtimestamp(sig["signal_time"]/1000,tz=timezone.utc).isoformat(),sig["bars_ago"],sig["entry"],sig["stop_loss"],sig["take_profit"],"TP" if sig["result"]==1 else ("SL" if sig["result"]==-1 else "OPEN"),sig["traded"],sig["rr"]])
    for name,headers,rows in [
        ("Recent_Signals",["Symbol","Category","Direction","Bars_Ago","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","WR_ALL_%","Closed_N","Traded_WR_%","Traded_Closed_N","Qualified"],recent),
        ("All_Symbol_Stats",["Symbol","Category","Direction","WR_ALL_%","Closed_N","Wins","Losses","Open","Signal_Age_D1","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","Traded_WR_%","Traded_Closed_N"],all_stats),
        ("Signal_Details",["Symbol","Category","Direction","Signal_Index","Signal_Time_UTC","Bars_Ago","Entry","Stop_Loss","Take_Profit","Result","Traded","RR"],details),
        ("Symbol_Mapping",["Input_Base","Binance_Symbol","Status","Reason"],mapping_rows),
        ("Run_Summary",["Metric","Value"],[[k,v] for k,v in summary.items()]),
    ]:
        sh=wb.create_sheet(name); sh.append(headers)
        for row in rows: sh.append(row)
    for sh in wb.worksheets: _style_sheet(sh)
    output_path.parent.mkdir(parents=True,exist_ok=True)
    wb.save(output_path)

def run_scan():
    bases=read_bases()
    server_time=int(http_json("/api/v3/time")["serverTime"])
    spot_map=get_spot_map()
    mapping=[]; eligible=[]
    for base in bases:
        sym=spot_map.get(base)
        if sym: eligible.append((base,sym)); mapping.append([base,sym,"ELIGIBLE","Active Binance Spot BASE/USDT"])
        else: mapping.append([base,"","NOT_AVAILABLE","No active Binance Spot BASE/USDT market"])
    results=[]; errors=[]
    # Conservative concurrency to limit public API request pressure.
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures={pool.submit(fetch_daily_1000_closed_plus_current,sym,server_time):(base,sym) for base,sym in eligible}
        for future in as_completed(futures):
            base,sym=futures[future]
            try:
                candles=future.result()
                results.append(analyze_symbol(sym,candles,min_wr=40.0,stats_n=100,fresh_bars=2))
            except Exception as exc:
                errors.append({"base":base,"symbol":sym,"error":str(exc)})
                for row in mapping:
                    if row[0]==base: row[2]="ERROR"; row[3]=str(exc); break
    results.sort(key=lambda x:x["symbol"])
    qualified=sum(x.get("qualified_count",0) for x in results)
    stamp=datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    summary={
        "run_time_utc":datetime.now(timezone.utc).isoformat(),
        "market":"Binance Spot","quote_asset":"USDT","timeframe":"1d",
        "requested_input_symbols":len(bases),"eligible_binance_spot_symbols":len(eligible),
        "symbols_scanned_successfully":len(results),"symbols_with_errors":len(errors),
        "qualified_signal_categories":qualified,"closed_daily_bars_per_symbol":1000,
        "current_forming_bar_used_for_entry_only":True,"signal_families":14,
        "signal_categories":28,"win_rate_basis":"WR_ALL","win_rate_minimum_percent":40,
        "win_rate_last_closed_signals_per_category":100,"freshness_closed_daily_bars":2,
        "stop_loss":"ATR(14) x 1.5","take_profit":"RR 2.0",
        "one_trade_at_a_time_global_per_symbol":True,"same_bar_tie_rule":"SL first",
        "api_keys_required":False,"orders_placed":False,
        "historical_results_exclude_fees_slippage_and_execution_costs":True,
        "errors_json":json.dumps(errors,ensure_ascii=False),
    }
    out=OUT_DIR/f"MEVERD_Ichimoku_Binance_Scan_{stamp}.xlsx"
    build_workbook(results,mapping,summary,out)
    latest=OUT_DIR/"MEVERD_Ichimoku_Binance_Scan_latest.xlsx"
    build_workbook(results,mapping,summary,latest)
    print(json.dumps({"output":str(out),"latest":str(latest),"summary":summary},ensure_ascii=False,indent=2))

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--self-test",action="store_true",help="offline validation only; no network calls")
    args=parser.parse_args()
    if args.self_test:
        import unittest
        suite=unittest.defaultTestLoader.discover(str(ROOT/"tests"))
        result=unittest.TextTestRunner(verbosity=2).run(suite)
        raise SystemExit(0 if result.wasSuccessful() else 1)
    run_scan()

if __name__=="__main__": main()
