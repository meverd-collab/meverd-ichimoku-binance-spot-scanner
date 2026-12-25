import tempfile
import unittest
import urllib.error
from email.message import Message
from io import BytesIO
from unittest.mock import patch
from pathlib import Path
from unittest.mock import Mock

from openpyxl import load_workbook

from ichimoku_scanner.engine import Candle, analyze_symbol

from ichimoku_scanner.kifpool_spot import (
    DAY,
    extract_markets,
    extract_search_rows,
    normalize_market,
    parse_candle_rows,
    build_report,
    persist_scan_state,
    load_scan_state,
    reusable_outcome,
    persist_candle_history,
    load_candle_history,
    fetch_market_history,
    HISTORY_URL,
    get_json,
)


class KifpoolSpotTests(unittest.TestCase):
    def test_get_json_retries_429_and_respects_retry_after(self):
        headers = Message()
        headers["Retry-After"] = "3"
        rate_limited = urllib.error.HTTPError(
            "https://api.kifpool.app/test", 429, "Too Many Requests", headers, None
        )
        with (
            patch("ichimoku_scanner.kifpool_spot.urllib.request.urlopen",
                  side_effect=[rate_limited, BytesIO(b'{"ok": true}')]),
            patch("ichimoku_scanner.kifpool_spot.time.sleep") as sleep,
        ):
            self.assertEqual(get_json("https://api.kifpool.app/test", retries=2), {"ok": True})
        sleep.assert_called_once_with(3.0)
    def test_normalizes_usdt_and_irt_pairs(self):
        usdt = normalize_market({
            "ticker": "BTCUSDT", "symbol": "BTC", "full_name": "BTCUSDT",
            "description": "Bitcoin", "exchange": "kifpool", "type": "crypto",
        })
        irt = normalize_market({
            "ticker": "BTCIRT", "symbol": "BTC", "full_name": "BTCIRT",
            "description": "Bitcoin Rial", "exchange": "kifpool", "type": "crypto",
        })
        self.assertEqual((usdt["base"], usdt["quote"]), ("BTC", "USDT"))
        self.assertEqual((irt["base"], irt["quote"]), ("BTC", "IRT"))

    def test_rejects_non_kifpool_and_non_crypto_results(self):
        self.assertIsNone(normalize_market({
            "ticker": "BTCUSDT", "symbol": "BTC",
            "exchange": "other", "type": "crypto",
        }))
        self.assertIsNone(normalize_market({
            "ticker": "BTCUSDT", "symbol": "BTC",
            "exchange": "kifpool", "type": "stock",
        }))

    def test_search_response_must_be_an_array(self):
        with self.assertRaisesRegex(RuntimeError, "not an array"):
            extract_search_rows({"data": []})

    def test_extract_markets_resolves_missing_currency_bases(self):
        currencies = [
            {"symbol": "BTC", "name": "Bitcoin", "faName": "بیت کوین", "slug": "bitcoin", "smallImage": ""},
            {"symbol": "ETH", "name": "Ethereum", "faName": "اتریوم", "slug": "ethereum", "smallImage": ""},
        ]
        btc = [{
            "ticker": "BTCUSDT", "symbol": "BTC", "full_name": "BTCUSDT",
            "description": "Bitcoin", "exchange": "kifpool", "type": "crypto",
        }]
        eth = [
            {"ticker": "ETHUSDT", "symbol": "ETH", "full_name": "ETHUSDT",
             "description": "Ethereum", "exchange": "kifpool", "type": "crypto"},
            {"ticker": "ETHIRT", "symbol": "ETH", "full_name": "ETHIRT",
             "description": "Ethereum Rial", "exchange": "kifpool", "type": "crypto"},
        ]

        def getter(url, params=None):
            if url.endswith("/api/spot/currencies"):
                return currencies
            if params["query"] == "":
                return btc
            if params["query"] == "ETH":
                return eth
            raise AssertionError(f"Unexpected query: {params}")

        markets = extract_markets(getter)
        self.assertEqual(
            [item["ticker"] for item in markets],
            ["BTCUSDT", "ETHIRT", "ETHUSDT"],
        )

    def test_parse_udf_history_splits_closed_and_current_daily_bars(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {
            "s": "ok",
            "t": [str(today - DAY), str(today)],
            "o": ["10", "11"],
            "h": ["12", "13"],
            "l": ["9", "10"],
            "c": ["11", "12"],
            "v": ["100", "120"],
        }
        closed, current, raw = parse_candle_rows(payload, now_s)
        self.assertEqual(len(closed), 1)
        self.assertEqual(closed[0][0], today - DAY)
        self.assertIsNotNone(current)
        self.assertEqual(current[0], today)
        self.assertEqual(raw, 2)

    def test_no_data_status_is_empty_not_a_fake_zero_candle(self):
        self.assertEqual(parse_candle_rows({"s": "no_data"}, 1_800_000_000), ([], None, 0))

    def test_history_error_status_is_reported(self):
        with self.assertRaisesRegex(RuntimeError, "status=error"):
            parse_candle_rows({"s": "error", "errmsg": "bad symbol"}, 1_800_000_000)

    def test_mismatched_ohlc_arrays_are_rejected(self):
        with self.assertRaisesRegex(RuntimeError, "mismatched OHLC arrays"):
            parse_candle_rows({
                "s": "ok", "t": ["1", "2"], "o": ["10"],
                "h": ["12", "13"], "l": ["9", "10"], "c": ["11", "12"],
            }, 1_800_000_000)

    def test_invalid_ohlc_values_are_discarded(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {
            "s": "ok", "t": [str(today)],
            "o": ["10"], "h": ["8"], "l": ["9"], "c": ["11"], "v": ["1"],
        }
        closed, current, raw = parse_candle_rows(payload, now_s)
        self.assertEqual(closed, [])
        self.assertIsNone(current)
        self.assertEqual(raw, 0)


    def test_partial_checkpoint_keeps_full_universe_and_marks_pending_pairs(self):
        market = {
            "ticker": "BTCUSDT", "symbol": "BTC", "base": "BTC", "quote": "USDT",
            "full_name": "BTCUSDT", "description": "Bitcoin",
        }
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "partial.xlsx"
            build_report([market], [market], [], 1_800_000_000, output)
            self.assertTrue(output.exists())
            workbook = load_workbook(output, read_only=True, data_only=True)
            diagnostics = workbook["Scan_Diagnostics"]
            self.assertEqual(diagnostics.cell(row=2, column=1).value, "BTCUSDT")
            self.assertEqual(diagnostics.cell(row=2, column=4).value, "NOT_PROCESSED")
            summary = {
                row[0]: row[1]
                for row in workbook["Summary"].iter_rows(min_row=2, values_only=True)
            }
            self.assertEqual(summary["pairs_not_yet_analyzed"], 1)
            workbook.close()

    def test_sqlite_state_reuses_only_successful_results_for_same_or_newer_closed_day(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            outcome = {
                "symbol": "BTCUSDT", "base": "BTC", "quote": "USDT",
                "closed": 2000, "raw": 2001, "last_closed_candle": (1_800_000_000 // DAY) * DAY,
                "status": "ANALYZED", "result": {"qualified_count": 2, "categories": []},
                "error": "",
            }
            persist_scan_state([outcome], db)
            # A result without durable OHLCV history must not be reused.
            self.assertIsNone(reusable_outcome("BTCUSDT", load_scan_state(db), (1_800_000_000 // DAY) * DAY))
            expected = (1_800_000_000 // DAY) * DAY
            history = [[expected - (199 - i) * DAY, 10+i, 12+i, 9+i, 11+i, 100+i]
                       for i in range(200)]
            history.append([expected + DAY, 210, 212, 209, 211, 300])
            persist_candle_history("BTCUSDT", history, db)
            state = load_scan_state(db)
            cached = reusable_outcome("BTCUSDT", state, (1_800_000_000 // DAY) * DAY)
            self.assertIsNotNone(cached)
            self.assertEqual(cached["result"]["qualified_count"], 2)
            self.assertEqual(cached["history_requests"], 0)
            self.assertIsNone(reusable_outcome("BTCUSDT", state, 1_800_000_001))
            self.assertIsNone(reusable_outcome("ETHUSDT", state, (1_800_000_000 // DAY) * DAY))


    def test_candle_history_upserts_deduplicates_and_keeps_latest_window(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            rows = [[i * DAY, 10+i, 12+i, 9+i, 11+i, 100+i] for i in range(1, 2004)]
            persist_candle_history("BTCUSDT", rows, db)
            # Repeated timestamps update rather than duplicate.
            persist_candle_history("BTCUSDT", [[2003 * DAY, 1, 3, 0.5, 2, 999]], db)
            saved = load_candle_history("BTCUSDT", db)
            self.assertEqual(len(saved), 2001)
            self.assertEqual(saved[-1][0], 2003 * DAY)
            self.assertEqual(saved[-1][5], 999)
            self.assertEqual(len({row[0] for row in saved}), len(saved))

    def test_incremental_fetch_merges_new_bars_and_recomputes_full_history(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            day_start = 2_000_000_000 // DAY * DAY
            old_closed = [
                [day_start - (205 - i) * DAY, 100+i, 103+i, 98+i, 101+i, 1000+i]
                for i in range(205)
            ]
            old_current = [day_start, 305, 308, 303, 307, 1500]
            persist_candle_history("BTCUSDT", old_closed + [old_current], db)
            now_s = day_start + DAY + 100
            new_current = [day_start + DAY, 306, 309, 304, 308, 1600]
            payload = {
                "s": "ok",
                "t": [str(day_start), str(day_start + DAY)],
                "o": [str(old_current[1]), str(new_current[1])],
                "h": [str(old_current[2]), str(new_current[2])],
                "l": [str(old_current[3]), str(new_current[3])],
                "c": [str(old_current[4]), str(new_current[4])],
                "v": [str(old_current[5]), str(new_current[5])],
            }
            calls = []
            def getter(url, params=None):
                calls.append((url, params))
                return payload

            market = {"ticker": "BTCUSDT", "symbol": "BTC", "base": "BTC", "quote": "USDT"}
            outcome = fetch_market_history(market, now_s, getter=getter, db_path=db)
            self.assertEqual(outcome["status"], "ANALYZED")
            self.assertEqual(outcome["history_mode"], "INCREMENTAL")
            self.assertEqual(outcome["closed"], 206)
            self.assertEqual(calls[0][0], HISTORY_URL)
            self.assertEqual(calls[0][1]["from"], str(day_start))
            saved = load_candle_history("BTCUSDT", db)
            self.assertEqual(len(saved), 207)
            self.assertEqual(saved[-1][0], day_start + DAY)
            # The result must equal a fresh analysis of the complete merged OHLCV window.
            self.assertEqual(outcome["result"]["closed_bars_used"], 206)
            candles = [
                Candle(open_time=int(r[0]) * 1000, open=r[1], high=r[2], low=r[3],
                       close=r[4], volume=r[5], close_time=(int(r[0]) + DAY) * 1000 - 1)
                for r in saved
            ]
            expected = analyze_symbol("BTCUSDT", candles, min_wr=40.0, stats_n=100, fresh_bars=2)
            self.assertEqual(outcome["result"]["signals"], expected["signals"])
            self.assertEqual(outcome["result"]["categories"], expected["categories"])

    def test_cache_rejects_non_contiguous_ohlcv_history(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            expected = (1_800_000_000 // DAY) * DAY
            outcome = {
                "symbol": "BTCUSDT", "base": "BTC", "quote": "USDT",
                "closed": 200, "raw": 201, "last_closed_candle": expected,
                "status": "ANALYZED", "result": {"qualified_count": 1}, "error": "",
            }
            persist_scan_state([outcome], db)
            history = [
                [expected - (204 - i) * DAY, 10+i, 12+i, 9+i, 11+i, 100+i]
                for i in range(205) if i != 80
            ]
            history.append([expected + DAY, 211, 213, 210, 212, 300])
            persist_candle_history("BTCUSDT", history, db)
            self.assertIsNone(
                reusable_outcome("BTCUSDT", load_scan_state(db), expected)
            )

    def test_incremental_gap_triggers_full_bootstrap_recovery(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            base_day = 2_000_000_000 // DAY * DAY
            old_closed = [
                [base_day - (205 - i) * DAY, 100+i, 103+i, 98+i, 101+i, 1000+i]
                for i in range(205)
            ]
            old_current = [base_day, 305, 308, 303, 307, 1500]
            persist_candle_history("BTCUSDT", old_closed + [old_current], db)

            now_s = base_day + 3 * DAY + 100
            def candle(stamp, index):
                open_price = 310 + index
                return [stamp, open_price, open_price + 3, open_price - 2,
                        open_price + 1, 1600 + index]

            gap_rows = [candle(base_day + 2 * DAY, 2), candle(base_day + 3 * DAY, 3)]
            complete_rows = old_closed + [
                old_current,
                candle(base_day + DAY, 1),
                candle(base_day + 2 * DAY, 2),
                candle(base_day + 3 * DAY, 3),
            ]

            def as_payload(rows):
                return {
                    "s": "ok",
                    "t": [str(row[0]) for row in rows],
                    "o": [str(row[1]) for row in rows],
                    "h": [str(row[2]) for row in rows],
                    "l": [str(row[3]) for row in rows],
                    "c": [str(row[4]) for row in rows],
                    "v": [str(row[5]) for row in rows],
                }

            calls = []
            def getter(url, params=None):
                calls.append(params)
                if len(calls) == 1:
                    return as_payload(gap_rows)
                return as_payload(complete_rows)

            market = {
                "ticker": "BTCUSDT", "symbol": "BTC",
                "base": "BTC", "quote": "USDT",
            }
            result = fetch_market_history(market, now_s, getter=getter, db_path=db)
            self.assertEqual(result["status"], "ANALYZED")
            self.assertEqual(result["history_mode"], "BOOTSTRAP_GAP_RECOVERY")
            self.assertEqual(result["history_requests"], 2)
            self.assertEqual(len(calls), 2)
            saved = load_candle_history("BTCUSDT", db)
            timestamps = [int(row[0]) for row in saved]
            self.assertTrue(all(
                timestamps[index] - timestamps[index - 1] == DAY
                for index in range(1, len(timestamps))
            ))
            self.assertEqual(timestamps[-1], base_day + 3 * DAY)


    def test_failed_outcome_does_not_overwrite_last_successful_result(self):
        with tempfile.TemporaryDirectory() as directory:
            db = Path(directory) / "state.sqlite"
            good = {
                "symbol": "BTCUSDT", "base": "BTC", "quote": "USDT",
                "closed": 2000, "raw": 2001, "last_closed_candle": (1_800_000_000 // DAY) * DAY,
                "status": "ANALYZED", "result": {"qualified_count": 1},
                "error": "",
            }
            persist_scan_state([good], db)
            expected = (1_800_000_000 // DAY) * DAY
            history = [[expected - (199 - i) * DAY, 10+i, 12+i, 9+i, 11+i, 100+i]
                       for i in range(200)]
            history.append([expected + DAY, 210, 212, 209, 211, 300])
            persist_candle_history("BTCUSDT", history, db)
            failed = {
                "symbol": "BTCUSDT", "base": "BTC", "quote": "USDT",
                "closed": 0, "raw": 0, "last_closed_candle": 0,
                "status": "ERROR", "result": None, "error": "temporary API error",
            }
            persist_scan_state([failed], db)
            state = load_scan_state(db)
            self.assertEqual(state["BTCUSDT"]["last_closed_candle"], (1_800_000_000 // DAY) * DAY)
            self.assertEqual(state["BTCUSDT"]["last_status"], "ERROR")
            self.assertIsNone(reusable_outcome("BTCUSDT", state, (1_800_000_000 // DAY) * DAY))


if __name__ == "__main__":
    unittest.main()
