"""Read-only CoinEx Spot market discovery; no account or order endpoints."""
from __future__ import annotations

import json
import urllib.error
import urllib.parse
import urllib.request
import time
from datetime import datetime, timezone
from pathlib import Path

from . import scanner

BASE_URL = "https://api.coinex.com/v2"
BASE_URL_V1 = "https://api.coinex.com/v1"


def coinex_http_json(path, params=None, max_attempts=4, base_url=None):
    url = (base_url or BASE_URL) + path
    if params:
        url += "?" + urllib.parse.urlencode(params)
    request = urllib.request.Request(
        url, headers={"User-Agent": "MEVERD-CoinEx-Spot-Diagnostics/1.0"}
    )
    retryable_statuses = {429, 500, 502, 503, 504}
    last_error = None
    for attempt in range(max_attempts):
        try:
            with urllib.request.urlopen(request, timeout=25) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload, dict) or payload.get("code") != 0:
                raise RuntimeError(f"CoinEx API returned an unsuccessful response: {payload!r}")
            return payload.get("data")
        except urllib.error.HTTPError as exc:
            body = exc.read().decode("utf-8", errors="replace")[:500]
            last_error = RuntimeError(
                f"CoinEx HTTP {exc.code} for {path}; response body: {body!r}"
            )
            if exc.code not in retryable_statuses or attempt + 1 >= max_attempts:
                raise last_error from exc
        except (urllib.error.URLError, TimeoutError) as exc:
            last_error = RuntimeError(f"CoinEx request failed for {path}: {exc}")
            if attempt + 1 >= max_attempts:
                raise last_error from exc
        time.sleep(2 ** attempt)
    raise last_error or RuntimeError(f"CoinEx request failed for {path}")


def is_active_spot_market(item):
    # CoinEx v2 documents "online" as the active market status.
    return str(item.get("status", "")).lower() == "online"


def build_spot_market_index(market_data):
    all_by_base, active_by_base = {}, {}
    for item in market_data:
        base = item.get("base_ccy")
        if not base:
            continue
        all_by_base.setdefault(base, []).append(item)
        if is_active_spot_market(item):
            active_by_base.setdefault(base, []).append(item)
    priority = {quote: i for i, quote in enumerate(scanner.QUOTE_PRIORITY)}
    selected = {}
    for base, markets in active_by_base.items():
        selected[base] = min(
            markets,
            key=lambda item: (
                priority.get(item.get("quote_ccy"), len(priority)),
                item.get("quote_ccy", ""),
                item.get("market", ""),
            ),
        )
    return selected, all_by_base, active_by_base


def build_market_diagnostics(records, market_data):
    selected, all_by_base, active_by_base = build_spot_market_index(market_data)
    diagnostics, active_pairs = [], []
    for base, exchange in records:
        all_markets = all_by_base.get(base, [])
        active_markets = active_by_base.get(base, [])
        chosen = selected.get(base)
        statuses = sorted({str(x.get("status", "UNKNOWN")) for x in all_markets})
        quotes = sorted({x.get("quote_ccy", "") for x in all_markets if x.get("quote_ccy")})
        if chosen:
            diagnosis = "ACTIVE_SPOT_FOUND"
            reason = "Online CoinEx Spot markets found; selected pair follows configured quote priority"
        elif all_markets and all(str(x.get("status", "")).lower() == "unconfirmed" for x in all_markets):
            diagnosis = "MARKET_STATUS_UNCONFIRMED"
            reason = "Market is listed by CoinEx v1 fallback, but this endpoint does not expose an online/offline status"
        elif all_markets:
            diagnosis = "BASE_LISTED_NO_ACTIVE_SPOT"
            reason = "Base asset is listed by CoinEx, but no market has online status"
        else:
            diagnosis = "BASE_NOT_LISTED"
            reason = "Exact base currency code not found in CoinEx Spot market list; aliases require manual verification"
        diagnostics.append([
            base, exchange, diagnosis, chosen.get("market", "") if chosen else "",
            chosen.get("quote_ccy", "") if chosen else "", len(all_markets),
            len(active_markets), "; ".join(quotes), "; ".join(statuses), reason,
        ])
        for item in active_markets:
            active_pairs.append([
                base, item.get("market", ""), item.get("quote_ccy", ""),
                item.get("status", ""), item.get("is_api_trading_available", ""),
                item.get("is_margin_available", ""),
            ])
    return diagnostics, active_pairs


def build_diagnostic_workbook(diagnostics, active_pairs, records, output_path, api_source='CoinEx API v2', fallback_note=''):
    from openpyxl import Workbook
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    counts = {}
    for row in diagnostics:
        counts[row[2]] = counts.get(row[2], 0) + 1
    summary.append(["Metric", "Value"])
    for row in [
        ["exchange", "CoinEx Spot"],
        ["api_source", api_source],
        ["v2_fallback_reason", fallback_note],
        ["input_unique_assets", len(records)],
        ["assets_with_active_spot_pairs", counts.get("ACTIVE_SPOT_FOUND", 0)],
        ["listed_but_no_active_spot_pair", counts.get("BASE_LISTED_NO_ACTIVE_SPOT", 0)],
        ["base_asset_not_listed", counts.get("BASE_NOT_LISTED", 0)],
        ["active_spot_pairs_for_input_assets", len(active_pairs)],
        ["quote_priority", " > ".join(scanner.QUOTE_PRIORITY) + " > other quotes alphabetically"],
        ["active_status_rule", "status == online"],
        ["orders_placed", False], ["private_api_keys_required", False],
    ]:
        summary.append(row)
    for name, headers, rows in [
        ("Symbol_Diagnostics",
         ["Input_Base", "Source_Exchanges", "Diagnosis", "Selected_CoinEx_Market",
          "Selected_Quote", "All_Listed_Market_Count", "Active_Spot_Market_Count",
          "All_Quote_Currencies", "Listed_Statuses", "Reason"], diagnostics),
        ("All_Active_Pairs",
         ["Input_Base", "CoinEx_Market", "Quote_Currency", "Status",
          "API_Trading_Available", "Margin_Available"], active_pairs),
    ]:
        ws = wb.create_sheet(name)
        ws.append(headers)
        for row in rows:
            ws.append(row)
    for ws in wb.worksheets:
        scanner._style_sheet(ws)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def normalize_v1_market_info(data):
    if not isinstance(data, dict):
        raise RuntimeError("CoinEx v1 /market/info did not return a market dictionary")
    markets = []
    for market_name, item in data.items():
        base = item.get("trading_name")
        quote = item.get("pricing_name")
        if not base or not quote:
            continue
        markets.append({
            "market": market_name,
            "base_ccy": base,
            "quote_ccy": quote,
            "status": "unconfirmed",
            "is_api_trading_available": None,
            "is_margin_available": None,
        })
    if not markets:
        raise RuntimeError("CoinEx v1 /market/info returned no parseable markets")
    return markets


def diagnose_markets():
    records = scanner.read_symbol_records()
    api_source = "CoinEx API v2"
    fallback_note = ""
    try:
        market_data = coinex_http_json("/spot/market")
        if not isinstance(market_data, list):
            raise RuntimeError("CoinEx v2 /spot/market did not return a market list")
    except RuntimeError as v2_error:
        fallback_note = str(v2_error)
        try:
            market_data = normalize_v1_market_info(
                coinex_http_json("/market/info", base_url=BASE_URL_V1)
            )
            api_source = "CoinEx API v1 fallback; market status unavailable"
        except RuntimeError as v1_error:
            api_source = "CoinEx API unavailable from this runner"
            fallback_note += " | v1 fallback failed: " + str(v1_error)
            diagnostics = [
                [base, exchange, "API_UNAVAILABLE", "", "", 0, 0, "", "",
                 "CoinEx public market endpoints returned gateway errors; no market absence is inferred"]
                for base, exchange in records
            ]
            active_pairs = []
    if api_source != "CoinEx API unavailable from this runner":
        diagnostics, active_pairs = build_market_diagnostics(records, market_data)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    out = scanner.OUT_DIR / f"MEVERD_CoinEx_Market_Diagnostics_{stamp}.xlsx"
    build_diagnostic_workbook(
        diagnostics, active_pairs, records, out, api_source=api_source,
        fallback_note=fallback_note
    )
    counts = {}
    for row in diagnostics:
        counts[row[2]] = counts.get(row[2], 0) + 1
    print(json.dumps({
        "output": str(out), "exchange": "CoinEx Spot",
        "api_source": api_source, "v2_fallback_reason": fallback_note,
        "input_unique_assets": len(records), "diagnosis_counts": counts,
        "active_spot_pairs": len(active_pairs),
        "orders_placed": False, "private_api_keys_required": False,
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    diagnose_markets()
