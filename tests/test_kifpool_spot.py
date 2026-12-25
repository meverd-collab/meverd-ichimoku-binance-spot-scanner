import tempfile
import unittest
import urllib.error
from email.message import Message
from io import BytesIO
from unittest.mock import patch
from pathlib import Path
from unittest.mock import Mock

from openpyxl import load_workbook

from ichimoku_scanner.kifpool_spot import (
    DAY,
    extract_markets,
    extract_search_rows,
    normalize_market,
    parse_candle_rows,
    build_report,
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


if __name__ == "__main__":
    unittest.main()
