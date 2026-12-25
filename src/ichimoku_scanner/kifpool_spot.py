"""Read-only Kifpool Spot full-universe scanner using the shared Ichimoku engine.

Market discovery uses the documented UDF search endpoint plus the public currency
directory. History uses TradingView UDF OHLCV arrays at daily resolution.
"""
from __future__ import annotations

import json
import math
import os
import sqlite3
import time
import threading
import urllib.parse
import urllib.request
import urllib.error
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .engine import Candle, analyze_symbol

API = "https://api.kifpool.app"
CURRENCIES_URL = f"{API}/api/spot/currencies"
SEARCH_URL = f"{API}/api/udf/search"
HISTORY_URL = f"{API}/api/udf/history"
DAY = 86400
TARGET_CLOSED = 2000
MIN_CLOSED = 200
MAX_WORKERS = 6  # History scan concurrency; discovery is deliberately serialized.
DISCOVERY_WORKERS = 1
REQUEST_TIMEOUT_SECONDS = 20
REQUEST_RETRIES = 5
PROGRESS_EVERY = 25
CHECKPOINT_EVERY = 50
SEARCH_LIMIT = 1000
ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "output"
STATE_DIR = ROOT / "data" / "kifpool"
STATE_DB = STATE_DIR / "state.sqlite"
LATEST_REPORT = OUT / "kifpool" / "latest.xlsx"
USER_AGENT = "MEVERD-Kifpool-ReadOnly-Scanner/1.0"
_SCHEMA_READY = set()
_SCHEMA_LOCK = threading.Lock()




def ensure_state_schema(db_path: Path = STATE_DB):
    """Create durable scan-state and OHLCV tables once per process."""
    key = str(db_path.resolve())
    if key in _SCHEMA_READY:
        return
    with _SCHEMA_LOCK:
        if key in _SCHEMA_READY:
            return
        db_path.parent.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(db_path, timeout=30) as connection:
            connection.execute("PRAGMA busy_timeout=30000")
            connection.execute("PRAGMA journal_mode=WAL")
            connection.execute("PRAGMA synchronous=FULL")
            connection.execute("""
                CREATE TABLE IF NOT EXISTS scan_state (
                    symbol TEXT PRIMARY KEY, base TEXT NOT NULL, quote TEXT NOT NULL,
                    last_closed_candle INTEGER NOT NULL DEFAULT 0, last_successful_scan TEXT,
                    last_status TEXT NOT NULL, last_error TEXT NOT NULL DEFAULT '',
                    closed_bars INTEGER NOT NULL DEFAULT 0, raw_bars INTEGER NOT NULL DEFAULT 0,
                    result_json TEXT
                )
            """)
            connection.execute("""
                CREATE TABLE IF NOT EXISTS candles (
                    symbol TEXT NOT NULL, candle_time INTEGER NOT NULL,
                    open REAL NOT NULL, high REAL NOT NULL, low REAL NOT NULL,
                    close REAL NOT NULL, volume REAL NOT NULL DEFAULT 0,
                    PRIMARY KEY (symbol, candle_time)
                )
            """)
            connection.execute("CREATE INDEX IF NOT EXISTS idx_candles_symbol_time ON candles(symbol, candle_time)")
            connection.commit()
        _SCHEMA_READY.add(key)


def load_scan_state(db_path: Path = STATE_DB) -> dict[str, dict]:
    """Load per-symbol scan state and available persisted candle coverage."""
    ensure_state_schema(db_path)
    with sqlite3.connect(db_path, timeout=30) as connection:
        rows = connection.execute("""
            SELECT symbol, base, quote, last_closed_candle, last_successful_scan,
                   last_status, last_error, closed_bars, raw_bars, result_json
            FROM scan_state
        """).fetchall()
        coverage = connection.execute("""
            SELECT symbol, COUNT(*), MIN(candle_time), MAX(candle_time)
            FROM candles GROUP BY symbol
        """).fetchall()
    keys = ("symbol", "base", "quote", "last_closed_candle", "last_successful_scan",
            "last_status", "last_error", "closed", "raw", "result_json")
    result = {row[0]: dict(zip(keys, row)) for row in rows}
    for symbol, count, first, latest in coverage:
        if symbol in result:
            count, first, latest = int(count), int(first), int(latest)
            result[symbol]["stored_candle_count"] = count
            result[symbol]["latest_stored_candle"] = latest
            result[symbol]["stored_history_contiguous"] = (
                first % DAY == 0 and latest % DAY == 0
                and (latest - first) // DAY + 1 == count
            )
    return result


def load_candle_history(symbol: str, db_path: Path = STATE_DB) -> list[list[float]]:
    """Return stored OHLCV rows in chronological order."""
    ensure_state_schema(db_path)
    with sqlite3.connect(db_path, timeout=30) as connection:
        rows = connection.execute("""
            SELECT candle_time, open, high, low, close, volume
            FROM candles WHERE symbol=? ORDER BY candle_time
        """, (symbol,)).fetchall()
    return [[int(t), float(o), float(h), float(l), float(c), float(v)]
            for t, o, h, l, c, v in rows]


def persist_candle_history(symbol: str, rows: list[list[float]], db_path: Path = STATE_DB):
    """Upsert OHLCV bars and retain latest 2,000 closed bars plus current bar."""
    if not rows:
        return
    ensure_state_schema(db_path)
    normalized = sorted({int(row[0]): row for row in rows}.values(), key=lambda row: int(row[0]))
    with sqlite3.connect(db_path, timeout=30) as connection:
        connection.execute("PRAGMA busy_timeout=30000")
        connection.execute("PRAGMA synchronous=FULL")
        connection.executemany("""
            INSERT INTO candles (symbol, candle_time, open, high, low, close, volume)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(symbol, candle_time) DO UPDATE SET
                open=excluded.open, high=excluded.high, low=excluded.low,
                close=excluded.close, volume=excluded.volume
        """, [(symbol, int(r[0]), float(r[1]), float(r[2]), float(r[3]),
               float(r[4]), float(r[5])) for r in normalized])
        connection.execute("""
            DELETE FROM candles WHERE symbol=? AND candle_time NOT IN (
                SELECT candle_time FROM candles WHERE symbol=?
                ORDER BY candle_time DESC LIMIT ?
            )
        """, (symbol, symbol, TARGET_CLOSED + 1))
        connection.commit()


def daily_history_is_contiguous(rows: list[list[float]]) -> bool:
    """Return true only for UTC daily bars with no missing or off-grid timestamps."""
    if not rows:
        return False
    timestamps = [int(row[0]) for row in rows]
    if any(stamp % DAY != 0 for stamp in timestamps):
        return False
    return all(
        timestamps[index] - timestamps[index - 1] == DAY
        for index in range(1, len(timestamps))
    )


def reusable_outcome(symbol: str, state: dict, expected_last_closed: int) -> dict | None:
    """Reuse only when the result and its rolling OHLCV history are both current."""
    item = state.get(symbol)
    if not item or item.get("last_status") != "ANALYZED":
        return None
    if int(item.get("last_closed_candle") or 0) < expected_last_closed:
        return None
    # A legacy result-only database must bootstrap OHLCV before it can be reused.
    if int(item.get("stored_candle_count") or 0) < MIN_CLOSED + 1:
        return None
    if not item.get("stored_history_contiguous"):
        return None
    if int(item.get("latest_stored_candle") or 0) < expected_last_closed + DAY:
        return None
    try:
        result = json.loads(item.get("result_json") or "null")
    except (TypeError, json.JSONDecodeError):
        return None
    if not isinstance(result, dict):
        return None
    return {
        "symbol": symbol, "base": item["base"], "quote": item["quote"],
        "closed": int(item.get("closed") or 0), "raw": int(item.get("raw") or 0),
        "last_closed_candle": int(item.get("last_closed_candle") or 0),
        "history_requests": 0, "history_mode": "SQLITE_CACHE",
        "status": "ANALYZED", "result": result, "error": "",
        "reused_from_state": True,
    }

def persist_scan_state(outcomes: list[dict], db_path: Path = STATE_DB):
    """Persist successful results and latest attempt statuses for the next run."""
    ensure_state_schema(db_path)  # creates state and OHLCV schemas on first use
    now_iso = datetime.now(timezone.utc).isoformat()
    with sqlite3.connect(db_path, timeout=30) as connection:
        connection.execute("PRAGMA busy_timeout=30000")
        connection.execute("PRAGMA synchronous=FULL")
        for item in outcomes:
            if item.get("reused_from_state"):
                continue
            if item.get("status") == "ANALYZED" and item.get("result"):
                connection.execute("""
                    INSERT INTO scan_state (
                        symbol, base, quote, last_closed_candle, last_successful_scan,
                        last_status, last_error, closed_bars, raw_bars, result_json
                    ) VALUES (?, ?, ?, ?, ?, 'ANALYZED', '', ?, ?, ?)
                    ON CONFLICT(symbol) DO UPDATE SET
                        base=excluded.base, quote=excluded.quote,
                        last_closed_candle=excluded.last_closed_candle,
                        last_successful_scan=excluded.last_successful_scan,
                        last_status='ANALYZED', last_error='',
                        closed_bars=excluded.closed_bars, raw_bars=excluded.raw_bars,
                        result_json=excluded.result_json
                """, (
                    item["symbol"], item["base"], item["quote"],
                    int(item.get("last_closed_candle") or 0), now_iso,
                    int(item.get("closed") or 0), int(item.get("raw") or 0),
                    json.dumps(item["result"], ensure_ascii=False, separators=(",", ":")),
                ))
            else:
                connection.execute("""
                    INSERT INTO scan_state (
                        symbol, base, quote, last_status, last_error
                    ) VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(symbol) DO UPDATE SET
                        base=excluded.base, quote=excluded.quote,
                        last_status=excluded.last_status, last_error=excluded.last_error
                """, (
                    item["symbol"], item["base"], item["quote"],
                    item.get("status", "ERROR"), item.get("error", ""),
                ))
        connection.commit()


def get_json(url: str, params: dict | None = None, retries: int = REQUEST_RETRIES):
    if params:
        url += "?" + urllib.parse.urlencode(params)
    last_error = None
    for attempt in range(retries):
        try:
            request = urllib.request.Request(
                url,
                headers={"Accept": "application/json", "User-Agent": USER_AGENT},
                method="GET",
            )
            with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT_SECONDS) as response:
                payload = json.loads(response.read().decode("utf-8"))
                return payload
        except urllib.error.HTTPError as exc:
            last_error = exc
            if attempt + 1 == retries:
                break
            # Respect Retry-After for rate limits and retry transient 5xx responses.
            if exc.code == 429 or 500 <= exc.code < 600:
                retry_after = exc.headers.get("Retry-After") if exc.headers else None
                try:
                    delay = float(retry_after) if retry_after else min(5 * (2 ** attempt), 60)
                except (TypeError, ValueError):
                    delay = min(5 * (2 ** attempt), 60)
                time.sleep(max(1, min(delay, 120)))
                continue
            break
        except Exception as exc:
            last_error = exc
            if attempt + 1 == retries:
                break
            time.sleep(min(2 ** attempt, 4))
    raise RuntimeError(f"Kifpool public GET failed: {url}: {last_error}")


def normalize_market(item: dict) -> dict | None:
    """Normalize one documented UDF search item into a spot pair."""
    if not isinstance(item, dict):
        return None
    if str(item.get("type") or "").lower() != "crypto":
        return None
    if str(item.get("exchange") or "").lower() != "kifpool":
        return None
    ticker = str(item.get("ticker") or "").strip().upper()
    base = str(item.get("symbol") or "").strip().upper()
    full_name = str(item.get("full_name") or ticker).strip().upper()
    if not ticker or not base or not ticker.startswith(base):
        return None
    quote = ticker[len(base):]
    if not quote:
        return None
    return {
        "ticker": ticker,
        "symbol": base,
        "base": base,
        "quote": quote,
        "full_name": full_name,
        "description": str(item.get("description") or ""),
        "exchange": "kifpool",
        "type": "crypto",
    }


def extract_search_rows(payload) -> list[dict]:
    if not isinstance(payload, list):
        raise RuntimeError("Kifpool UDF search response is not an array")
    return [normalized for item in payload if (normalized := normalize_market(item))]


def extract_markets(getter=get_json) -> list[dict]:
    """Discover the full currency universe, then resolve each listed quote variant."""
    currencies_payload = getter(CURRENCIES_URL)
    if not isinstance(currencies_payload, list):
        raise RuntimeError("Kifpool currencies endpoint did not return an array")
    currency_symbols = sorted({
        str(item.get("symbol") or "").strip().upper()
        for item in currencies_payload
        if isinstance(item, dict) and item.get("symbol")
    })

    # First try the UDF search endpoint without a query. If it returns a partial
    # page, resolve every currency not represented by that response individually.
    initial_payload = getter(
        SEARCH_URL,
        {"query": "", "type": "crypto", "exchange": "kifpool", "limit": SEARCH_LIMIT},
    )
    markets = extract_search_rows(initial_payload)
    represented_bases = {item["base"] for item in markets}
    missing_bases = [symbol for symbol in currency_symbols if symbol not in represented_bases]

    def search_base(base: str) -> list[dict]:
        payload = getter(
            SEARCH_URL,
            {"query": base, "type": "crypto", "exchange": "kifpool", "limit": 30},
        )
        return [
            item for item in extract_search_rows(payload)
            if item["base"] == base
        ]

    if missing_bases:
        # Search is a separate, rate-limited API stage; keep base lookups serialized.
        with ThreadPoolExecutor(max_workers=DISCOVERY_WORKERS) as pool:
            futures = {pool.submit(search_base, base): base for base in missing_bases}
            for future in as_completed(futures):
                markets.extend(future.result())

    by_ticker = {}
    for market in markets:
        by_ticker[market["ticker"]] = market
    if not by_ticker:
        raise RuntimeError(
            "Kifpool returned no spot pairs from UDF search; full-universe discovery cannot proceed"
        )
    return sorted(by_ticker.values(), key=lambda item: item["ticker"])


def market_parts(market: dict) -> tuple[str, str]:
    return (
        str(market.get("base") or market.get("symbol") or "").upper(),
        str(market.get("quote") or "").upper(),
    )


def market_symbol(market: dict) -> str:
    return str(market.get("ticker") or "").strip().upper()


def market_status(market: dict) -> str:
    # UDF search documents listing metadata, not an explicit tradable/active flag.
    return "LISTED_BY_UDF_SEARCH"


def is_active_spot(market: dict) -> bool:
    # This means listed in Kifpool's crypto search universe, not independently
    # verified order-book availability.
    return bool(market_symbol(market))


def parse_candle_rows(payload, now_s: int):
    if not isinstance(payload, dict):
        raise RuntimeError("Kifpool UDF history response is not an object")
    status = str(payload.get("s") or "").lower()
    if status == "no_data":
        return [], None, 0
    if status != "ok":
        raise RuntimeError(
            f"Kifpool UDF history status={status or 'missing'}: {payload.get('errmsg', '')}"
        )

    timestamps = payload.get("t") or []
    opens = payload.get("o") or []
    highs = payload.get("h") or []
    lows = payload.get("l") or []
    closes = payload.get("c") or []
    volumes = payload.get("v") or []
    if not all(isinstance(values, list) for values in (
        timestamps, opens, highs, lows, closes, volumes
    )):
        raise RuntimeError("Kifpool UDF history OHLCV fields must be arrays")
    if not (len(timestamps) == len(opens) == len(highs) == len(lows) == len(closes)):
        raise RuntimeError("Kifpool UDF history returned mismatched OHLC arrays")
    if volumes and len(volumes) != len(timestamps):
        raise RuntimeError("Kifpool UDF history returned a mismatched volume array")

    by_time = {}
    for index, raw_stamp in enumerate(timestamps):
        try:
            stamp = int(float(raw_stamp))
            values = [
                float(opens[index]), float(highs[index]),
                float(lows[index]), float(closes[index]),
            ]
            volume = float(volumes[index]) if volumes else 0.0
        except (TypeError, ValueError, OverflowError):
            continue
        if stamp > 10_000_000_000:
            stamp //= 1000
        if stamp < 0 or stamp % DAY != 0:
            continue
        if not all(math.isfinite(value) for value in values + [volume]):
            continue
        open_, high, low, close = values
        if min(open_, high, low, close) <= 0:
            continue
        if high < max(open_, close, low) or low > min(open_, close, high):
            continue
        by_time[stamp] = [stamp, open_, high, low, close, volume]

    ordered = [by_time[stamp] for stamp in sorted(by_time)]
    closed = [row for row in ordered if row[0] + DAY <= now_s]
    current = [row for row in ordered if row[0] <= now_s < row[0] + DAY]
    return closed[-TARGET_CLOSED:], (current[-1] if current else None), len(ordered)


def fetch_market_history(market: dict, now_s: int, getter=get_json, db_path: Path = STATE_DB):
    """Fetch only bars after the stored tail, merge SQLite history, then analyze the full window."""
    symbol = market_symbol(market)
    base, quote = market_parts(market)
    if not symbol or not base or not quote:
        raise RuntimeError(f"Invalid Kifpool UDF market metadata: {market!r}")

    day_start = (now_s // DAY) * DAY
    bootstrap_from = day_start - (TARGET_CLOSED + 10) * DAY
    stored = load_candle_history(symbol, db_path)
    if stored and daily_history_is_contiguous(stored):
        # UDF ranges are inclusive: overlap the last stored bar, then deduplicate by timestamp.
        from_ts = int(stored[-1][0])
        history_mode = "INCREMENTAL"
    else:
        # Missing/corrupt stored coverage is never extended incrementally.
        stored = []
        from_ts = bootstrap_from
        history_mode = "BOOTSTRAP"

    def request_history(start_ts: int):
        payload = getter(HISTORY_URL, {
            "symbol": symbol, "resolution": "D", "from": str(start_ts),
            "to": str(now_s), "countback": str(TARGET_CLOSED + 10),
        })
        return parse_candle_rows(payload, now_s)

    fetched_closed, current, raw_count = request_history(from_ts)
    history_requests = 1

    def merge_history(existing, new_closed, new_current):
        merged_rows = {int(row[0]): row for row in existing}
        for row in new_closed:
            merged_rows[int(row[0])] = row
        if new_current is not None:
            merged_rows[int(new_current[0])] = new_current
        ordered_rows = [merged_rows[stamp] for stamp in sorted(merged_rows)]
        closed_rows = [
            row for row in ordered_rows if int(row[0]) + DAY <= now_s
        ][-TARGET_CLOSED:]
        return closed_rows, new_current

    closed, current = merge_history(stored, fetched_closed, current)
    history_rows = closed + ([current] if current is not None else [])

    # If incremental data leaves any hole, retry once from a full bootstrap range.
    if history_mode == "INCREMENTAL" and (
        current is None or current[0] != day_start
        or not daily_history_is_contiguous(history_rows)
    ):
        fetched_closed, current, raw_count = request_history(bootstrap_from)
        history_requests += 1
        closed, current = merge_history([], fetched_closed, current)
        history_rows = closed + ([current] if current is not None else [])
        history_mode = "BOOTSTRAP_GAP_RECOVERY"

    common = {
        "symbol": symbol, "base": base, "quote": quote,
        "closed": len(closed), "raw": raw_count, "history_requests": history_requests,
        "last_closed_candle": int(closed[-1][0]) if closed else 0,
        "history_mode": history_mode,
    }

    if current is None or current[0] != day_start:
        return {**common, "status": "NO_CURRENT_BAR", "result": None,
                "error": "Kifpool UDF history did not return the current UTC daily candle"}
    if not daily_history_is_contiguous(history_rows):
        return {**common, "status": "HISTORY_GAP", "result": None,
                "error": "Daily OHLCV history contains missing or non-UTC-aligned candles; state was not updated"}

    # Persist only a validated contiguous window that includes today's current bar.
    persist_candle_history(symbol, history_rows, db_path)

    if len(closed) < MIN_CLOSED:
        return {**common, "status": "BELOW_MIN_HISTORY", "result": None,
                "error": f"Requires at least {MIN_CLOSED} closed daily candles"}

    candles = [
        Candle(open_time=int(row[0]) * 1000, open=float(row[1]),
               high=float(row[2]), low=float(row[3]), close=float(row[4]),
               volume=float(row[5]), close_time=(int(row[0]) + DAY) * 1000 - 1)
        for row in closed + [current]
    ]
    result = analyze_symbol(symbol, candles, min_wr=40.0, stats_n=100, fresh_bars=2)
    result["exchange"] = "Kifpool Spot"
    result["history_requests"] = 1
    result["history_mode"] = history_mode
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
        ["exchange", "Kifpool Spot"],
        ["currencies_endpoint", CURRENCIES_URL],
        ["symbol_search_endpoint", SEARCH_URL],
        ["history_endpoint", HISTORY_URL],
        ["scan_time_utc", datetime.fromtimestamp(scan_time_s, timezone.utc).isoformat()],
        ["all_kifpool_spot_pairs_discovered", len(all_markets)],
        ["listed_spot_market_pairs", len(active_markets)],
        ["unique_base_assets_in_listed_markets", len({market_parts(m)[0] for m in active_markets if market_parts(m)[0]})],
        ["pairs_with_history_and_current_bar_analyzed", len(analyzed)],
        ["pairs_warmup_only_200_to_202_closed_bars", len(warmup)],
        ["pairs_below_200_closed_bars", len(below)],
        ["pairs_without_current_daily_bar", len(no_current)],
        ["pairs_with_data_or_api_errors", len(errors)],
        ["pairs_reused_from_previous_state", sum(1 for x in outcomes if x.get("reused_from_state"))],
        ["pairs_bootstrapped_from_full_history", sum(1 for x in outcomes if x.get("history_mode") == "BOOTSTRAP")],
        ["pairs_updated_incrementally", sum(1 for x in outcomes if x.get("history_mode") == "INCREMENTAL")],
        ["ohlcv_history_storage", "SQLite candles table; latest 2,000 closed daily bars plus current bar per symbol"],
        ["incremental_fetch_rule", "Fetch from latest stored candle timestamp with inclusive overlap, upsert/deduplicate, then recompute the full rolling strategy window."],
        ["pairs_newly_scanned_this_run", sum(1 for x in outcomes if not x.get("reused_from_state"))],
        ["latest_closed_utc_candle", datetime.fromtimestamp((scan_time_s // DAY) * DAY - DAY, timezone.utc).isoformat()],
        ["pairs_not_yet_analyzed", len(active_markets) - len(outcomes)],
        ["closed_daily_candles_target", TARGET_CLOSED],
        ["minimum_closed_daily_candles", MIN_CLOSED],
        ["total_historical_signal_events", signal_events],
        ["qualified_signal_rows", qualified_count],
        ["signal_categories", 28],
        ["timeframe", "1d"],
        ["win_rate_filter_percent", 40],
        ["freshness_closed_daily_bars", 2],
        ["api_keys_required", False],
        ["private_endpoints_used", False],
        ["orders_placed", False],
        ["listing_rule", "UDF search result with exchange=kifpool and type=crypto; trading availability is not separately exposed"],
        ["strategy_engine", "Shared ichimoku_scanner.engine.analyze_symbol; unchanged"],
        ["history_note", "Up to 2,000 closed UTC daily candles plus the current forming daily candle; OHLCV history is persisted per symbol in SQLite."],
    ]
    for row in metrics:
        summary.append(row)

    market_ws = wb.create_sheet("Exchange_Market_List")
    market_ws.append([
        "Kifpool_Symbol", "Base_Asset", "Quote_Asset", "Listing_Status",
        "Ticker", "Included_In_Scan", "Full_Name", "Description",
    ])
    active_symbols = {market_symbol(m) for m in active_markets}
    for market in all_markets:
        base, quote = market_parts(market)
        market_ws.append([
            market_symbol(market), base, quote, market_status(market),
            market.get("ticker", ""), market_symbol(market) in active_symbols,
            market.get("full_name", ""), market.get("description", ""),
        ])

    diag = wb.create_sheet("Scan_Diagnostics")
    diag.append([
        "Kifpool_Symbol", "Base_Asset", "Quote_Asset", "Scan_Status",
        "Result_Source", "History_Mode", "Last_Closed_Candle_UTC",
        "Closed_Daily_Bars", "Raw_Bars_Returned", "History_GET_Requests",
        "Signal_Events", "Qualified_Categories", "Error",
    ])
    outcome_by_symbol = {item["symbol"]: item for item in outcomes}
    for market in active_markets:
        symbol = market_symbol(market)
        item = outcome_by_symbol.get(symbol)
        if item is None:
            base, quote = market_parts(market)
            diag.append([symbol, base, quote, "NOT_PROCESSED", "NOT_AVAILABLE", "NOT_AVAILABLE", "",
                         0, 0, 0, 0, 0, "Not processed before the latest checkpoint."])
            continue
        result = item.get("result") or {}
        diag.append([
            item["symbol"], item["base"], item["quote"], item["status"],
            "SQLITE_CACHE" if item.get("reused_from_state") else f"LIVE_API_{item.get('history_mode', 'UNKNOWN')}",
            item.get("history_mode", "SQLITE_CACHE" if item.get("reused_from_state") else "UNKNOWN"),
            datetime.fromtimestamp(item.get("last_closed_candle", 0), timezone.utc).isoformat()
            if item.get("last_closed_candle") else "",
            item["closed"], item["raw"], item.get("history_requests", 0),
            result.get("total_signal_events", 0), result.get("qualified_count", 0),
            item.get("error", ""),
        ])

    stats = wb.create_sheet("All_Category_Stats")
    stats.append([
        "Kifpool_Symbol", "Category", "Direction", "All_Win_Rate_At_Signal_%",
        "Closed_N", "Wins", "Losses", "Open", "Latest_Signal_Age_D1",
        "Latest_Signal_State", "Traded_Win_Rate_At_Signal_%",
        "Traded_Closed_N", "Qualified",
    ])
    recent = wb.create_sheet("Recent_Signals")
    recent.append([
        "Kifpool_Symbol", "Category", "Direction", "Bars_Ago", "Signal_Time_UTC",
        "Entry", "Stop_Loss", "Take_Profit", "State", "All_Win_Rate_At_Signal_%",
        "Closed_N", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N", "Qualified",
    ])
    qualified = wb.create_sheet("Qualified_Signals")
    qualified.append([
        "Kifpool_Symbol", "Base_Asset", "Quote_Asset", "Category", "Direction",
        "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses", "Open",
        "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss", "Take_Profit",
        "State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N",
    ])
    details = wb.create_sheet("Signal_Details")
    details.append([
        "Kifpool_Symbol", "Category", "Direction", "Signal_Time_UTC", "Bars_Ago",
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
    temporary_path = output_path.with_name(output_path.stem + ".tmp.xlsx")
    wb.save(temporary_path)
    os.replace(temporary_path, output_path)


def run():
    all_markets = extract_markets()
    if not all_markets:
        raise RuntimeError("Kifpool returned an empty Spot market universe")
    listed_markets = [market for market in all_markets if is_active_spot(market)]
    if not listed_markets:
        raise RuntimeError("Kifpool UDF search returned no listed crypto pairs")

    now_s = int(datetime.now(timezone.utc).timestamp())
    expected_last_closed = (now_s // DAY) * DAY - DAY
    output_path = LATEST_REPORT
    state = load_scan_state()
    outcomes = []
    pending_markets = []
    reused = 0
    for market in listed_markets:
        symbol = market_symbol(market)
        cached = reusable_outcome(symbol, state, expected_last_closed)
        if cached is not None:
            outcomes.append(cached)
            reused += 1
        else:
            pending_markets.append(market)
    print(json.dumps({
        "stage": "market_universe_loaded",
        "all_search_results": len(all_markets),
        "listed_crypto_pairs": len(listed_markets),
        "pairs_selected_for_scan": len(listed_markets),
        "history_workers": MAX_WORKERS,
        "discovery_workers": DISCOVERY_WORKERS,
        "checkpoint_every_completed_pairs": CHECKPOINT_EVERY,
        "previous_state_symbols": len(state),
        "reused_without_history_download": reused,
        "symbols_requiring_scan": len(pending_markets),
        "latest_closed_utc_candle": datetime.fromtimestamp(expected_last_closed, timezone.utc).isoformat(),
        "strategy_engine": "shared_unchanged",
        "live_data_mode": "public_read_only",
        "market_status_note": "UDF search listing; explicit tradable status is not exposed by this API",
    }, ensure_ascii=False), flush=True)

    completed = len(outcomes)
    newly_completed = 0
    failed = 0
    # The report always covers the full current universe. Successful results from
    # the same latest closed UTC candle are reused from SQLite; only stale, new,
    # or previously unsuccessful symbols make history requests.
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(fetch_market_history, market, now_s): market for market in pending_markets}
        for future in as_completed(futures):
            market = futures[future]
            try:
                outcomes.append(future.result())
            except Exception as exc:
                failed += 1
                base, quote = market_parts(market)
                outcomes.append({
                    "symbol": market_symbol(market), "base": base, "quote": quote,
                    "closed": 0, "raw": 0, "history_requests": 1,
                    "status": "ERROR", "result": None,
                    "error": f"{type(exc).__name__}: {exc}",
                })
            completed += 1
            newly_completed += 1

            if newly_completed % PROGRESS_EVERY == 0 or newly_completed == len(pending_markets):
                print(json.dumps({
                    "stage": "scan_progress",
                    "completed": completed,
                    "total": len(listed_markets),
                    "remaining": len(listed_markets) - completed,
                    "analyzed": sum(1 for item in outcomes if item["status"] == "ANALYZED"),
                    "reused_from_state": reused,
                    "newly_scanned": newly_completed,
                    "errors": failed,
                    "workers": MAX_WORKERS,
                }, ensure_ascii=False), flush=True)

            if newly_completed % CHECKPOINT_EVERY == 0 or newly_completed == len(pending_markets):
                persist_scan_state(outcomes)
                build_report(all_markets, listed_markets, outcomes, now_s, output_path)
                print(json.dumps({
                    "stage": "excel_checkpoint_saved",
                    "completed": completed,
                    "total": len(listed_markets),
                    "workbook": str(output_path.relative_to(ROOT)),
                    "state_database": str(STATE_DB.relative_to(ROOT)),
                }, ensure_ascii=False), flush=True)

    persist_scan_state(outcomes)
    if not pending_markets:
        build_report(all_markets, listed_markets, outcomes, now_s, output_path)
        print(json.dumps({
            "stage": "excel_checkpoint_saved",
            "completed": len(listed_markets),
            "total": len(listed_markets),
            "workbook": str(output_path.relative_to(ROOT)),
            "reused_from_state": reused,
        }, ensure_ascii=False), flush=True)

    incomplete_statuses = {"ERROR", "NO_CURRENT_BAR", "HISTORY_GAP", "NOT_PROCESSED"}
    incomplete_symbols = [
        item["symbol"] for item in outcomes
        if item.get("status") in incomplete_statuses
    ]
    if len(outcomes) != len(listed_markets):
        incomplete_symbols.extend(
            market_symbol(market) for market in listed_markets
            if market_symbol(market) not in {item["symbol"] for item in outcomes}
        )

    summary = {
        "exchange": "Kifpool Spot",
        "markets_discovered": len(all_markets),
        "listed_pairs_selected": len(listed_markets),
        "processed": len(outcomes),
        "reused_from_previous_state": reused,
        "newly_scanned": len(pending_markets),
        "analyzed": sum(1 for item in outcomes if item["status"] == "ANALYZED"),
        "warmup_only": sum(1 for item in outcomes if item["status"] == "WARMUP_ONLY"),
        "below_min_history": sum(1 for item in outcomes if item["status"] == "BELOW_MIN_HISTORY"),
        "no_current_bar": sum(1 for item in outcomes if item["status"] == "NO_CURRENT_BAR"),
        "errors": failed,
        "not_processed": len(listed_markets) - len(outcomes),
        "qualified_signal_rows": sum(
            item["result"]["qualified_count"]
            for item in outcomes if item.get("result") and item["status"] == "ANALYZED"
        ),
        "workbook": str(output_path.relative_to(ROOT)),
        "read_only": True,
        "orders_placed": False,
        "complete": not incomplete_symbols,
        "incomplete_symbols": sorted(set(incomplete_symbols)),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2), flush=True)
    if incomplete_symbols:
        raise RuntimeError(
            "Kifpool scan is incomplete; the last known-good Release state must not be replaced. "
            f"Incomplete symbols: {len(set(incomplete_symbols))}"
        )
    return summary

def main():
    run()


if __name__ == "__main__":
    main()
