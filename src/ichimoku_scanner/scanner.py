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
MAX_SYMBOLS_PER_RUN=1500
MIN_CLOSED_BARS=200
MAX_CLOSED_BARS=2000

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

def read_symbol_records():
    """Read legacy one-column lists or Total List TSV records (symbol, exchange)."""
    selected_file=Path(os.environ.get("SYMBOL_FILE",str(SYMBOL_FILE)))
    exchange_labels={}
    for line in selected_file.read_text(encoding="utf-8-sig").splitlines():
        raw=line.strip()
        if not raw or raw.startswith("#"):
            continue
        parts=raw.split("\t",1)
        # Ignore a real TSV header, regardless of capitalization or UTF-8 BOM.
        # Headerless legacy symbol lists continue through the normal parser.
        if (len(parts)>1
            and parts[0].strip().casefold()=="symbol"
            and parts[1].strip().casefold()=="exchange"):
            continue
        symbol=parts[0].strip().upper()
        exchange=parts[1].strip() if len(parts)>1 else ""
        if not symbol:
            continue
        # Defensive filtering for imported provider lists.
        if symbol.endswith("ICON"):
            continue
        if exchange and __import__("re").fullmatch(r"(?i)bit\s*\d+",exchange.strip()):
            continue
        base=symbol[:-4] if symbol.endswith("USDT") else symbol
        # Remove exchange/provider annotations in parentheses for Binance base lookup.
        base=base.split("(",1)[0].strip()
        if not base:
            continue
        labels=exchange_labels.setdefault(base,[])
        if exchange and exchange not in labels:
            labels.append(exchange)
    if not exchange_labels:
        raise RuntimeError("The symbol input file is empty after filtering")
    # Binance history is fetched once per normalized base asset. If that base
    # appears at multiple source exchanges, preserve every label in the report.
    return [(base,"; ".join(labels)) for base,labels in exchange_labels.items()]

def read_bases():
    return [base for base,_ in read_symbol_records()]

def get_spot_map():
    info=http_json("/api/v3/exchangeInfo")
    mapping={}
    for item in info.get("symbols",[]):
        if (item.get("quoteAsset")=="USDT" and item.get("status")=="TRADING"
            and item.get("isSpotTradingAllowed",False)):
            mapping[item.get("baseAsset")]=item["symbol"]
    return mapping

def get_candle_limit():
    try:
        value=int(os.environ.get("CANDLE_LIMIT",str(MAX_CLOSED_BARS)))
    except (TypeError,ValueError):
        raise ValueError("CANDLE_LIMIT must be an integer between 200 and 2000")
    if value<MIN_CLOSED_BARS or value>MAX_CLOSED_BARS:
        raise ValueError(f"CANDLE_LIMIT must be between {MIN_CLOSED_BARS} and {MAX_CLOSED_BARS}")
    return value

def fetch_daily_history(symbol, server_time, candle_limit=None):
    """Fetch the requested 200-2,000 closed daily bars plus today's forming bar.

    Binance returns at most 1,000 klines per request, so older pages are fetched
    only when needed. Shorter exchange histories remain valid.
    """
    target=get_candle_limit() if candle_limit is None else int(candle_limit)
    if target<MIN_CLOSED_BARS or target>MAX_CLOSED_BARS:
        raise ValueError(f"candle_limit must be between {MIN_CLOSED_BARS} and {MAX_CLOSED_BARS}")
    recent=http_json("/api/v3/klines",{"symbol":symbol,"interval":"1d","limit":1000})
    if not isinstance(recent,list) or not recent:
        raise RuntimeError(f"{symbol}: Binance returned no daily candles")
    raw=list(recent)
    raw.sort(key=lambda x:int(x[0]))
    forming=[x for x in raw if int(x[6])>=server_time]
    current=forming[0] if forming else None
    closed=[x for x in raw if int(x[6])<server_time]
    while len(closed)<target and len(raw)>=1000:
        oldest_open=min(int(x[0]) for x in raw)
        remaining=target-len(closed)
        try:
            older=http_json("/api/v3/klines",{
                "symbol":symbol,"interval":"1d","endTime":oldest_open-1,
                "limit":min(1000,remaining)})
        except Exception:
            # Keep the history already retrieved if an optional older page fails.
            break
        if not isinstance(older,list) or not older:
            break
        raw.extend(older)
        raw.sort(key=lambda x:int(x[0]))
        closed=[x for x in raw if int(x[6])<server_time]
    closed=closed[-target:]
    selected=closed+([current] if current is not None else [])
    candles=[Candle(open_time=int(x[0]),open=float(x[1]),high=float(x[2]),
                    low=float(x[3]),close=float(x[4]),volume=float(x[5]),
                    close_time=int(x[6])) for x in selected]
    return {"candles":candles,"closed_bars_available":len(closed),
            "closed_bars_used":min(len(closed),target),
            "history_capped_at_requested_limit":len(closed)>=target,
            "current_bar_available":current is not None}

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
    ws.append(["Symbol","Exchange","Category","Direction","All_Win_Rate_At_Signal_%","Closed_N","Wins","Losses","Open","Signal_Age_D1","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","Traded_Win_Rate_At_Signal_%","Traded_Closed_N","Data_Status","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit"])
    all_stats=[]; recent=[]; details=[]
    for result in results:
        status=result.get("data_status","ERROR")
        if status=="BELOW_MIN_HISTORY":
            continue
        meta=[status,result.get("closed_bars_available",""),result.get("closed_bars_used",""),
              result.get("current_bar_available",False),result.get("history_capped_at_requested_limit",False)]
        for stat in result["categories"]:
            a=stat["all_stats"]; t=stat["traded_stats"]; latest=stat["latest_traded_signal"]
            all_stats.append([result["symbol"],result.get("exchange",""),stat["category"],stat["direction"],_safe_num(a["win_rate"]),a["closed"],a["wins"],a["losses"],a["open"],latest["bars_ago"] if latest else "",datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat() if latest else "",latest["entry"] if latest else "",latest["stop_loss"] if latest else "",latest["take_profit"] if latest else "",latest["state"] if latest else "",_safe_num(t["win_rate"]),t["closed"],*meta])
            if latest and latest["bars_ago"]<=2:
                recent.append([result["symbol"],result.get("exchange",""),stat["category"],stat["direction"],latest["bars_ago"],datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat(),latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],a["win_rate"],a["closed"],t["win_rate"],t["closed"],stat["qualified"],*meta[1:]])
            if stat["qualified"]:
                ws.append([result["symbol"],result.get("exchange",""),stat["category"],stat["direction"],a["win_rate"],a["closed"],a["wins"],a["losses"],a["open"],latest["bars_ago"],datetime.fromtimestamp(latest["signal_time"]/1000,tz=timezone.utc).isoformat(),latest["entry"],latest["stop_loss"],latest["take_profit"],latest["state"],t["win_rate"],t["closed"],*meta])
        for sig in result["signals"]:
            details.append([sig["symbol"],result.get("exchange",""),sig["category"],sig["direction"],sig["signal_index"],datetime.fromtimestamp(sig["signal_time"]/1000,tz=timezone.utc).isoformat(),sig["bars_ago"],sig["entry"],sig["stop_loss"],sig["take_profit"],"TP" if sig["result"]==1 else ("SL" if sig["result"]==-1 else "OPEN"),sig["traded"],sig["rr"],*meta])
    for name,headers,rows in [
        ("Recent_Signals",["Symbol","Exchange","Category","Direction","Bars_Ago","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","All_Win_Rate_At_Signal_%","Closed_N","Traded_Win_Rate_At_Signal_%","Traded_Closed_N","Qualified","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit"],recent),
        ("All_Symbol_Stats",["Symbol","Exchange","Category","Direction","All_Win_Rate_At_Signal_%","Closed_N","Wins","Losses","Open","Signal_Age_D1","Signal_Time_UTC","Entry","Stop_Loss","Take_Profit","State","Traded_Win_Rate_At_Signal_%","Traded_Closed_N","Data_Status","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit"],all_stats),
        ("Signal_Details",["Symbol","Exchange","Category","Direction","Signal_Index","Signal_Time_UTC","Bars_Ago","Entry","Stop_Loss","Take_Profit","Result","Traded","RR","Data_Status","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit"],details),
        ("Symbol_Mapping",["Input_Base","Binance_Symbol","Status","Reason","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit","Exchange"],mapping_rows),
        ("Run_Summary",["Metric","Value"],[[k,v] for k,v in summary.items()]),
    ]:
        sh=wb.create_sheet(name); sh.append(headers)
        for row in rows: sh.append(row)
    for sh in wb.worksheets: _style_sheet(sh)
    output_path.parent.mkdir(parents=True,exist_ok=True)
    wb.save(output_path)

def run_scan():
    candle_limit=get_candle_limit()
    records=read_symbol_records()
    bases=[base for base,_ in records]
    exchange_by_base={base:exchange for base,exchange in records}
    selected_bases=bases[:MAX_SYMBOLS_PER_RUN]
    deferred_bases=bases[MAX_SYMBOLS_PER_RUN:]
    server_time=int(http_json("/api/v3/time")["serverTime"])
    spot_map=get_spot_map()
    mapping=[]; eligible=[]; mapping_index={}
    for base in selected_bases:
        sym=spot_map.get(base)
        if sym:
            eligible.append((base,sym))
            mapping_index[base]=len(mapping)
            mapping.append([base,sym,"PENDING","", "", "", False, False, exchange_by_base.get(base,"")])
        else:
            mapping_index[base]=len(mapping)
            mapping.append([base,"","NOT_AVAILABLE","No active Binance Spot BASE/USDT market","","",False,False,exchange_by_base.get(base,"")])
    for base in deferred_bases:
        mapping.append([base,"","DEFERRED_OVER_CAP",f"Run cap is {MAX_SYMBOLS_PER_RUN} symbols; input order preserved","","",False,False,exchange_by_base.get(base,"")])
    results=[]; errors=[]
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures={pool.submit(fetch_daily_history,sym,server_time,candle_limit):(base,sym) for base,sym in eligible}
        for future in as_completed(futures):
            base,sym=futures[future]
            row=mapping[mapping_index[base]]
            try:
                data=future.result()
                row[4]=data["closed_bars_available"]
                row[5]=data["closed_bars_used"]
                row[6]=data["current_bar_available"]
                row[7]=data["history_capped_at_requested_limit"]
                if not data["current_bar_available"]:
                    row[5]=0
                    row[2]="NO_CURRENT_BAR"
                    row[3]="No currently forming daily candle returned; no signal entry reference available"
                    continue
                if data["closed_bars_available"]<MIN_CLOSED_BARS:
                    row[5]=0
                    row[2]="BELOW_MIN_HISTORY"
                    row[3]=f"Requires at least {MIN_CLOSED_BARS} closed daily bars"
                    continue
                result=analyze_symbol(sym,data["candles"],min_wr=40.0,stats_n=100,fresh_bars=2)
                result["exchange"]=exchange_by_base.get(base,"")
                result["closed_bars_available"]=data["closed_bars_available"]
                result["closed_bars_used"]=data["closed_bars_used"]
                result["history_capped_at_requested_limit"]=data["history_capped_at_requested_limit"]
                result["current_bar_available"]=data["current_bar_available"]
                row[2]=result["data_status"]
                row[3]="Signal engine evaluated" if result["data_status"]=="ANALYZED" else "History meets coverage minimum; EMA(200) warm-up requires 203 closed bars"
                results.append(result)
            except Exception as exc:
                errors.append({"base":base,"symbol":sym,"error":str(exc)})
                row[2]="ERROR"; row[3]=str(exc)
    results.sort(key=lambda x:x["symbol"])
    qualified=sum(x.get("qualified_count",0) for x in results)
    analyzed=sum(x.get("data_status")=="ANALYZED" for x in results)
    warmup=sum(x.get("data_status")=="WARMUP_ONLY" for x in results)
    below=sum(row[2]=="BELOW_MIN_HISTORY" for row in mapping)
    no_current=sum(row[2]=="NO_CURRENT_BAR" for row in mapping)
    capped=sum(bool(row[7]) for row in mapping)
    stamp=datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    summary={
        "run_time_utc":datetime.now(timezone.utc).isoformat(),
        "market":"Binance Spot","quote_asset":"USDT","timeframe":"1d",
        "symbol_list":os.environ.get("SYMBOL_LIST","Tabdil List"),
        "symbol_file":Path(os.environ.get("SYMBOL_FILE",str(SYMBOL_FILE))).name,
        "requested_input_symbols":len(bases),"max_symbols_per_run":MAX_SYMBOLS_PER_RUN,
        "symbols_selected_for_run":len(selected_bases),"symbols_deferred_over_cap":len(deferred_bases),
        "eligible_binance_spot_symbols":len(eligible),
        "symbols_analyzed":analyzed,"symbols_warmup_only":warmup,
        "symbols_below_min_history":below,"symbols_without_current_bar":no_current,
        "symbols_with_errors":len(errors),"symbols_at_requested_candle_limit":capped,
        "qualified_signal_rows":qualified,"closed_daily_bars_minimum":MIN_CLOSED_BARS,
        "closed_daily_bars_maximum_used":MAX_CLOSED_BARS,
        "closed_daily_bars_requested":get_candle_limit(),
        "closed_daily_bars_per_symbol":f"Requested up to {get_candle_limit()}; paginated in batches of 1,000",
        "current_forming_bar_used_for_entry_only":True,"signal_families":14,
        "signal_categories":28,"win_rate_basis":"WR_ALL_POINT_IN_TIME_BEFORE_ENTRY",
        "traded_win_rate_basis":"TRADES_CLOSED_BEFORE_SIGNAL_ENTRY",
        "point_in_time_stats_exclude_current_and_unresolved_signals":True,"win_rate_minimum_percent":40,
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
