import io
import json
import unittest
import urllib.error
from unittest.mock import patch
from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory

from ichimoku_scanner import ramzinex_spot as r


class RamzinexSpotTests(unittest.TestCase):
    def test_get_json_falls_back_to_official_host_after_403(self):
        payload = {"status": 0, "data": [{"pair_id": 2}]}
        denied = urllib.error.HTTPError(
            "https://publicapi.ramzinex.com/exchange/api/v1.0/exchange/pairs",
            403, "Forbidden", {}, None,
        )
        with patch.object(r.urllib.request, "urlopen",
                          side_effect=[denied, io.BytesIO(json.dumps(payload).encode())]) as mocked:
            result = r.get_json(r.MARKETS_URL)
        self.assertEqual(result, payload)
        self.assertEqual(mocked.call_count, 2)
        first_req = mocked.call_args_list[0].args[0]
        second_req = mocked.call_args_list[1].args[0]
        self.assertEqual(first_req.full_url, r.MARKETS_URL)
        self.assertEqual(
            second_req.full_url,
            r.MARKETS_URL.replace("https://publicapi.ramzinex.com", "https://ramzinex.com"),
        )
        self.assertEqual(second_req.get_header("Origin"), "https://ramzinex.com")
        self.assertEqual(second_req.get_method(), "GET")

    def test_get_json_rejects_non_ramzinex_host(self):
        with self.assertRaises(ValueError):
            r.get_json("https://example.com/api")

    def test_extract_markets_direct_list(self):
        rows = [{"pair_id": 2}, {"pair_id": 3}]
        self.assertEqual(r.extract_markets({"status": 0, "data": rows}), rows)

    def test_extract_markets_nested_pairs(self):
        rows = [{"pair_id": 2}]
        self.assertEqual(r.extract_markets({"status": 0, "data": {"pairs": rows}}), rows)

    def test_extract_markets_rejects_unknown_schema(self):
        with self.assertRaises(RuntimeError):
            r.extract_markets({"status": 0, "data": {}})

    def test_market_fields_and_chart_symbol(self):
        market = {
            "pair_id": 2,
            "base_currency_symbol": {"en": "btc"},
            "quote_currency_symbol": {"en": "irr"},
            "trading_chart_settings": {"ramzinex": "BTC_IRR"},
        }
        self.assertEqual(r.market_base(market), "BTC")
        self.assertEqual(r.market_quote(market), "IRR")
        self.assertEqual(r.market_chart_symbol(market), "BTC_IRR")

    def test_market_nested_currency_fallback(self):
        market = {
            "id": 7,
            "base_currency": {"symbol": {"en": "eth"}},
            "quote_currency": {"symbol": {"en": "usdt"}},
        }
        self.assertEqual(r.market_pair_id(market), "7")
        self.assertEqual(r.market_chart_symbol(market), "ETH_USDT")

    def test_suspended_market_filter(self):
        self.assertFalse(r.market_is_listed({"is_temporarily_suspended": True}))
        self.assertTrue(r.market_is_listed({"is_temporarily_suspended": False}))
        self.assertTrue(r.market_is_listed({}))

    def test_market_status_is_not_guessed(self):
        self.assertEqual(r.market_status_label({}), "LISTED_STATUS_NOT_EXPOSED")
        self.assertEqual(r.market_status_label({"is_temporarily_suspended": False}), "NOT_SUSPENDED")

    def test_parse_daily_rows_closed_and_current(self):
        now = int(datetime(2026, 12, 21, 12, tzinfo=timezone.utc).timestamp())
        today = int(datetime(2026, 12, 21, 0, tzinfo=timezone.utc).timestamp())
        yesterday = today - r.DAY
        payload = {
            "s": "ok",
            "t": [yesterday, today],
            "o": [100, 110], "h": [105, 115], "l": [95, 108],
            "c": [103, 112], "v": [10, 12],
        }
        closed, current, raw = r.parse_daily_rows(payload, now)
        self.assertEqual(len(closed), 1)
        self.assertEqual(closed[0][0], yesterday)
        self.assertEqual(current[0], today)
        self.assertEqual(raw, 2)

    def test_parse_no_data(self):
        self.assertEqual(r.parse_daily_rows({"s": "no_data"}, 1000), ([], None, 0))

    def test_parse_rejects_bad_ohlc(self):
        now = int(datetime(2026, 12, 21, 12, tzinfo=timezone.utc).timestamp())
        today = int(datetime(2026, 12, 21, 0, tzinfo=timezone.utc).timestamp())
        payload = {"s": "ok", "t": [today], "o": [100], "h": [90],
                   "l": [95], "c": [105], "v": [1]}
        closed, current, raw = r.parse_daily_rows(payload, now)
        self.assertEqual((closed, current, raw), ([], None, 0))

    def test_report_contains_full_diagnostic_sheets(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "report.xlsx"
            r.build_report([], [], [], 1797854400, path)
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            self.assertEqual(
                wb.sheetnames,
                ["Summary", "Exchange_Market_List", "Scan_Diagnostics",
                 "All_Category_Stats", "Recent_Signals", "Qualified_Signals", "Signal_Details"],
            )
            wb.close()


if __name__ == "__main__":
    unittest.main()
