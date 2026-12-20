"""Read-only Gate EU Spot market and 2,000-candle connectivity probe."""
from __future__ import annotations
import json, os, time, urllib.parse, urllib.request
from datetime import datetime, timezone
from pathlib import Path
from . import scanner
BASE_URL = "https://api.gateeu.com/api/v4"
DAY = 86400

def gate_http_json(path, params=None, retries=3):
    url = BASE_URL + path
    if params: url += "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"Accept":"application/json","User-Agent":"MEVERD-GateEU-ReadOnly-Probe/1.0"})
    last_error = None
    for attempt in range(retries):
        try:
            with urllib.request.urlopen(req, timeout=25) as response:
                return json.loads(response.read().decode("utf-8"))
        except Exception as exc:
            last_error = exc
            if attempt + 1 >= retries: break
            time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"Gate EU request failed for {path}: {last_error}")

def is_tradable(pair):
    return str(pair.get("trade_status", "")).lower() == "tradable"

def build_pair_index(pairs):
    all_by_base, active_by_base = {}, {}
    for pair in pairs:
        base = pair.get("base")
        if not base: continue
        all_by_base.setdefault(base, []).append(pair)
        if is_tradable(pair): active_by_base.setdefault(base, []).append(pair)
    priority = {quote:i for i, quote in enumerate(scanner.QUOTE_PRIORITY)}
    selected = {}
    for base, markets in active_by_base.items():
        selected[base] = min(markets, key=lambda x:(priority.get(x.get("quote"),len(priority)),x.get("quote",""),x.get("id","")))
    return selected, all_by_base, active_by_base

def fetch_daily_candles(pair, target=2000):
    if target < 1 or target > 2000: raise ValueError("target must be between 1 and 2000")
    today = int(datetime.now(timezone.utc).replace(hour=0,minute=0,second=0,microsecond=0).timestamp())
    start = today - target * DAY
    candles, cursor = {}, start
    while cursor < today:
        end = min(cursor + 999 * DAY, today - 1)
        payload = gate_http_json("/spot/candlesticks", {"currency_pair":pair,"interval":"1d","from":cursor,"to":end})
        if not isinstance(payload,list): raise RuntimeError(f"Unexpected candle response type for {pair}")
        for row in payload:
            if not isinstance(row,list) or len(row)<7: raise RuntimeError(f"Malformed Gate EU candle row for {pair}: {row!r}")
            stamp=int(row[0])
            if stamp < today: candles[stamp]=row
        cursor=end+1
    return [candles[k] for k in sorted(candles)][-target:]

def build_report(records,pairs,candle_pair,candles,output_path):
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    from openpyxl.utils import get_column_letter
    selected,all_by_base,active_by_base=build_pair_index(pairs)
    diagnostics,active_rows=[],[]
    for base,source in records:
        allm=all_by_base.get(base,[]); active=active_by_base.get(base,[]); chosen=selected.get(base)
        if chosen: status,reason="ACTIVE_SPOT_FOUND","Gate EU pair is tradable (buy and sell enabled)"
        elif allm: status,reason="LISTED_NOT_TRADABLE","Base asset is listed, but no pair has trade_status=tradable"
        else: status,reason="BASE_NOT_LISTED","Exact base ticker not found; aliases are not auto-mapped"
        diagnostics.append([base,source,status,chosen.get("id","") if chosen else "",chosen.get("quote","") if chosen else "",len(allm),len(active),"; ".join(sorted({p.get("quote","") for p in allm if p.get("quote")})),"; ".join(sorted({str(p.get("trade_status","UNKNOWN")) for p in allm})),reason])
        for p in active: active_rows.append([base,p.get("id",""),p.get("quote",""),p.get("trade_status",""),p.get("type","")])
    wb=Workbook(); summary=wb.active; summary.title="Summary"
    counts={}
    for row in diagnostics: counts[row[2]]=counts.get(row[2],0)+1
    summary.append(["Metric","Value"])
    for row in [
        ["exchange","Gate EU Spot"],["api_base",BASE_URL],["input_unique_assets",len(records)],
        ["assets_with_tradable_spot_pairs",counts.get("ACTIVE_SPOT_FOUND",0)],
        ["listed_without_tradable_pair",counts.get("LISTED_NOT_TRADABLE",0)],
        ["base_asset_not_listed",counts.get("BASE_NOT_LISTED",0)],
        ["all_tradable_pairs_for_input_assets",len(active_rows)],["candle_test_pair",candle_pair],
        ["requested_closed_daily_candles",2000],["closed_daily_candles_received",len(candles)],
        ["candle_test_passed",len(candles)==2000],
        ["candle_schema","timestamp, quote_volume, close, high, low, open, base_volume"],
        ["quote_priority"," > ".join(scanner.QUOTE_PRIORITY)+" > other quotes alphabetically"],
        ["api_keys_required",False],["private_endpoints_used",False],["orders_placed",False]]:
        summary.append(row)
    sheets=[
      ("Symbol_Diagnostics",["Input_Base","Source_Exchanges","Diagnosis","Selected_GateEU_Pair","Selected_Quote","All_Listed_Pair_Count","Tradable_Pair_Count","All_Quote_Currencies","Trade_Statuses","Reason"],diagnostics),
      ("All_Tradable_Pairs",["Input_Base","GateEU_Pair","Quote_Currency","Trade_Status","Pair_Type"],active_rows),
      ("BTC_2000_Daily_Candles",["Timestamp_UTC","Quote_Volume","Close","High","Low","Open","Base_Volume"],[[datetime.fromtimestamp(int(r[0]),timezone.utc).isoformat(),*r[1:7]] for r in candles])]
    for name,headers,rows in sheets:
        ws=wb.create_sheet(name); ws.append(headers)
        for row in rows: ws.append(row)
    for ws in wb.worksheets:
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]:
            cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="243B53"); cell.alignment=Alignment(wrap_text=True,vertical="center")
        ws.row_dimensions[1].height=30
        for col in ws.columns:
            letter=get_column_letter(col[0].column)
            width=min(42,max(12,max((len(str(c.value)) if c.value is not None else 0) for c in col[:250])+2))
            ws.column_dimensions[letter].width=width
    output_path.parent.mkdir(parents=True,exist_ok=True); wb.save(output_path)
    return counts,len(active_rows)

def run_probe():
    os.environ["SYMBOL_FILE"]=os.environ.get("SYMBOL_FILE","data/input/TOTAL_LIST.tsv")
    records=scanner.read_symbol_records()
    pairs=gate_http_json("/spot/currency_pairs")
    if not isinstance(pairs,list) or not pairs: raise RuntimeError("Gate EU /spot/currency_pairs returned no pair list")
    selected,_,_=build_pair_index(pairs)
    candle_pair=selected.get("BTC",{}).get("id","BTC_USDT")
    candles=fetch_daily_candles(candle_pair,2000)
    stamp=datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    out=scanner.OUT_DIR/f"MEVERD_GateEU_Spot_Probe_{stamp}.xlsx"
    counts,active_count=build_report(records,pairs,candle_pair,candles,out)
    result={"output":str(out),"api_base":BASE_URL,"input_unique_assets":len(records),"exchange_pairs_returned":len(pairs),"diagnosis_counts":counts,"tradable_pairs_for_input_assets":active_count,"candle_pair":candle_pair,"closed_daily_candles_received":len(candles),"requested_candles":2000,"candle_test_passed":len(candles)==2000,"api_keys_required":False,"private_endpoints_used":False,"orders_placed":False}
    print(json.dumps(result,ensure_ascii=False,indent=2))
    if len(candles)!=2000: raise RuntimeError(f"Gate EU candle coverage test failed: received {len(candles)}/2000 candles")
    return result

if __name__=="__main__": run_probe()
