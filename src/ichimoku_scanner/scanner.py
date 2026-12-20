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
        # Preserve every supplied asset; never silently filter by provider label.
        # Do not strip USDT when USDT itself is the asset code.
        base=symbol[:-4] if len(symbol)>4 and symbol.endswith("USDT") else symbol
        # Remove exchange/provider annotations in parentheses for Binance base lookup.
        base=base.split("(",1)[0].strip()
        if not base:
            continue
        labels=exchange_labels.setdefault(base,[])
        if exchange and exchange not in labels:
            labels.append(exchange)
    if not exchange_labels:
        raise RuntimeError("The symbol input file contains no valid symbol rows")
    # Binance history is fetched once per normalized base asset. If that base
    # appears at multiple source exchanges, preserve every label in the report.
    return [(base,"; ".join(labels)) for base,labels in exchange_labels.items()]

def read_bases():
    return [base for base,_ in read_symbol_records()]

QUOTE_PRIORITY = [
    "USDT", "USDC", "FDUSD", "TUSD", "USDP", "DAI", "USDE", "USDS", "BUSD", "BTC", "ETH", "BNB",
    "EUR", "TRY", "BRL", "GBP", "AUD", "JPY", "RUB", "PLN", "UAH",
]

def is_active_spot_market(item):
    return item.get("status") == "TRADING" and item.get("isSpotTradingAllowed") is True

def build_spot_market_index(exchange_info):
    """Index all active Spot pairs and choose one deterministic quote per base."""
    all_by_base = {}
    active_by_base = {}
    for item in exchange_info.get("symbols", []):
        base = item.get("baseAsset")
        if not base:
            continue
        all_by_base.setdefault(base, []).append(item)
        if is_active_spot_market(item):
            active_by_base.setdefault(base, []).append(item)
    priority = {quote: index for index, quote in enumerate(QUOTE_PRIORITY)}
    selected = {}
    for base, markets in active_by_base.items():
        selected[base] = min(
            markets,
            key=lambda item: (
                priority.get(item.get("quoteAsset"), len(priority)),
                item.get("quoteAsset", ""),
                item.get("symbol", ""),
            ),
        )
    return selected, all_by_base, active_by_base

def get_spot_map():
    info = http_json("/api/v3/exchangeInfo")
    selected, _, _ = build_spot_market_index(info)
    return {base: item["symbol"] for base, item in selected.items()}

def build_market_diagnostics(records, exchange_info):
    selected, all_by_base, active_by_base = build_spot_market_index(exchange_info)
    diagnostics, active_pairs = [], []
    for base, exchange in records:
        all_markets = all_by_base.get(base, [])
        active_markets = active_by_base.get(base, [])
        chosen = selected.get(base)
        listed_statuses = sorted({item.get("status", "UNKNOWN") for item in all_markets})
        all_quotes = sorted({item.get("quoteAsset", "") for item in all_markets if item.get("quoteAsset")})
        if chosen:
            status = "ACTIVE_SPOT_FOUND"
            reason = "Active Spot pairs found; selected pair follows configured quote priority"
        elif all_markets:
            status = "BASE_LISTED_NO_ACTIVE_SPOT"
            reason = "Base asset exists in exchangeInfo, but no active Spot-tradable pair was found"
        else:
            status = "BASE_NOT_LISTED"
            reason = "Exact base-asset code not present in exchangeInfo; possible alias needs manual verification"
        diagnostics.append([
            base, exchange, status, chosen.get("symbol", "") if chosen else "",
            chosen.get("quoteAsset", "") if chosen else "", len(all_markets),
            len(active_markets), "; ".join(all_quotes), "; ".join(listed_statuses), reason,
        ])
        for item in active_markets:
            active_pairs.append([
                base, item.get("symbol", ""), item.get("quoteAsset", ""),
                item.get("status", ""), item.get("isSpotTradingAllowed", False),
            ])
    return diagnostics, active_pairs

def build_diagnostic_workbook(diagnostics, active_pairs, records, output_path):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    counts = {}
    for row in diagnostics:
        counts[row[2]] = counts.get(row[2], 0) + 1
    summary.append(["Metric", "Value"])
    for row in [
        ["input_unique_assets", len(records)],
        ["assets_with_active_spot_pairs", counts.get("ACTIVE_SPOT_FOUND", 0)],
        ["listed_but_no_active_spot_pair", counts.get("BASE_LISTED_NO_ACTIVE_SPOT", 0)],
        ["base_asset_not_listed", counts.get("BASE_NOT_LISTED", 0)],
        ["active_spot_pairs_for_input_assets", len(active_pairs)],
        ["quote_priority", " > ".join(QUOTE_PRIORITY) + " > other quotes alphabetically"],
        ["orders_placed", False], ["private_api_keys_required", False],
    ]:
        summary.append(row)
    for name, headers, rows in [
        ("Symbol_Diagnostics",
         ["Input_Base", "Source_Exchanges", "Diagnosis", "Selected_Binance_Pair",
          "Selected_Quote", "All_Listed_Pair_Count", "Active_Spot_Pair_Count",
          "All_Quote_Assets", "Listed_Statuses", "Reason"], diagnostics),
        ("All_Active_Pairs",
         ["Input_Base", "Binance_Symbol", "Quote_Asset", "Status", "Spot_Trading_Allowed"], active_pairs),
    ]:
        ws = wb.create_sheet(name)
        ws.append(headers)
        for row in rows:
            ws.append(row)
    for ws in wb.worksheets:
        _style_sheet(ws)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

def diagnose_markets():
    records = read_symbol_records()
    exchange_info = http_json("/api/v3/exchangeInfo")
    diagnostics, active_pairs = build_market_diagnostics(records, exchange_info)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    out = OUT_DIR / f"MEVERD_Binance_Market_Diagnostics_{stamp}.xlsx"
    build_diagnostic_workbook(diagnostics, active_pairs, records, out)
    counts = {}
    for row in diagnostics:
        counts[row[2]] = counts.get(row[2], 0) + 1
    print(json.dumps({
        "output": str(out), "input_unique_assets": len(records),
        "diagnosis_counts": counts, "active_spot_pairs": len(active_pairs),
        "orders_placed": False, "private_api_keys_required": False,
    }, ensure_ascii=False, indent=2))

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
        ("Symbol_Mapping",["Input_Base","Binance_Symbol","Status","Reason","Closed_Bars_Available","Closed_Bars_Used","Current_Bar_Available","History_Capped_At_Requested_Limit","Exchange","Quote_Asset"],mapping_rows),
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
    exchange_info=http_json("/api/v3/exchangeInfo")
    selected_markets, all_markets_by_base, active_markets_by_base = build_spot_market_index(exchange_info)
    mapping=[]; eligible=[]; mapping_index={}
    for base in selected_bases:
        market=selected_markets.get(base)
        if market:
            sym=market["symbol"]
            quote=market.get("quoteAsset","")
            eligible.append((base,sym))
            mapping_index[base]=len(mapping)
            mapping.append([base,sym,"PENDING","", "", "", False, False, exchange_by_base.get(base,""),quote])
        else:
            mapping_index[base]=len(mapping)
            if all_markets_by_base.get(base):
                status="NO_ACTIVE_SPOT_PAIR"
                reason="Base asset is listed, but no active Spot-tradable pair is available"
            else:
                status="BASE_NOT_LISTED"
                reason="Exact base-asset code not found in Binance exchangeInfo"
            mapping.append([base,"",status,reason,"","",False,False,exchange_by_base.get(base,""),""])
    for base in deferred_bases:
        mapping.append([base,"","DEFERRED_OVER_CAP",f"Run cap is {MAX_SYMBOLS_PER_RUN} symbols; input order preserved","","",False,False,exchange_by_base.get(base,""),""])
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
    selected_quote_counts={}
    for base,sym in eligible:
        quote=selected_markets[base].get("quoteAsset","")
        selected_quote_counts[quote]=selected_quote_counts.get(quote,0)+1
    active_pair_count=sum(len(active_markets_by_base.get(base,[])) for base in selected_bases)
    stamp=datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    summary={
        "run_time_utc":datetime.now(timezone.utc).isoformat(),
        "market":"Binance Spot","quote_asset":"MULTI (selected per base asset)","timeframe":"1d",
        "quote_selection_policy":"USDT, USDC, FDUSD, TUSD, USDP, DAI, USDE, USDS, BUSD, BTC, ETH, BNB, then other quotes alphabetically",
        "active_spot_pairs_for_input_assets":active_pair_count,
        "selected_quote_asset_counts":json.dumps(selected_quote_counts,sort_keys=True),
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
    parser.add_argument("--diagnose-markets",action="store_true",help="read-only diagnosis of all active Binance Spot quote pairs; no candle scan")
    args=parser.parse_args()
    if args.diagnose_markets:
        diagnose_markets()
        return
    if args.self_test:
        import unittest
        suite=unittest.defaultTestLoader.discover(str(ROOT/"tests"))
        result=unittest.TextTestRunner(verbosity=2).run(suite)
        raise SystemExit(0 if result.wasSuccessful() else 1)
    run_scan()

if __name__=="__main__": main()
