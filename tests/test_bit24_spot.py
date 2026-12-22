import unittest
from unittest.mock import Mock

from ichimoku_scanner.bit24_spot import (
    DAY,
    extract_markets,
    is_active_spot,
    market_parts,
    market_status,
    market_symbol,
    parse_candle_rows,
    select_scan_markets,
)


class Bit24SpotTests(unittest.TestCase):
    def test_extract_markets_reads_all_pages_and_checks_total(self):
        pages = {
            1: {"success": True, "data": {"total_data": 3, "last_page": 2, "results": [
                {"id": 1, "market_name": "BTC/IRT"},
                {"id": 2, "market_name": "ETH/IRT"},
            ]}},
            2: {"success": True, "data": {"total_data": 3, "last_page": 2, "results": [
                {"id": 3, "market_name": "BTC/USDT"},
            ]}},
        }
        getter = Mock(side_effect=lambda _url, params: pages[params["page"]])
        rows = extract_markets(getter)
        self.assertEqual(len(rows), 3)
        self.assertEqual(getter.call_count, 2)

    def test_extract_markets_rejects_incomplete_pagination(self):
        payload = {"success": True, "data": {"total_data": 5, "last_page": 1, "results": [{"id": 1}]}}
        with self.assertRaisesRegex(RuntimeError, "pagination incomplete"):
            extract_markets(Mock(return_value=payload))

    def test_market_parts_from_nested_coins(self):
        market = {"market_name": "BTC/IRT", "base_coin": {"symbol": "BTC"}, "quote_coin": {"symbol": "IRT"}}
        self.assertEqual(market_parts(market), ("BTC", "IRT"))
        self.assertEqual(market_symbol(market), "BTC_IRT")

    def test_market_parts_fallback_to_market_name(self):
        self.assertEqual(market_parts({"market_name": "eth/usdt"}), ("ETH", "USDT"))

    def test_active_spot_market_status(self):
        self.assertTrue(is_active_spot({"bot_order_status": {"index": 1, "name": "فعال"}}))
        self.assertFalse(is_active_spot({"bot_order_status": {"index": 0, "name": "غیرفعال"}}))
        self.assertFalse(is_active_spot({"bot_order_status": {"name": "غیرفعال"}}))
        self.assertFalse(is_active_spot({}))
        self.assertEqual(market_status({}), "STATUS_NOT_EXPOSED")

    def test_candle_rows_parse_and_split_closed_current(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {"success": True, "data": {"results": [
            {"t": today, "o": "10", "h": "12", "l": "9", "c": "11", "v": "5"},
            {"t": today - DAY, "o": "11", "h": "13", "l": "10", "c": "12", "v": "6"},
        ]}}
        closed, current, raw = parse_candle_rows(payload, now_s)
        self.assertEqual(len(closed), 1)
        self.assertEqual(closed[0][0], today - DAY)
        self.assertIsNotNone(current)
        self.assertEqual(current[0], today)
        self.assertEqual(raw, 2)

    def test_candle_rows_support_millisecond_timestamp(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {"data": {"results": [
            {"t": today * 1000, "o": 10, "h": 12, "l": 9, "c": 11, "v": 5}
        ]}}
        closed, current, raw = parse_candle_rows(payload, now_s)
        self.assertEqual(closed, [])
        self.assertIsNotNone(current)
        self.assertEqual(current[0], today)
        self.assertEqual(raw, 1)

    def test_invalid_ohlc_rows_are_dropped(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {"data": {"results": [
            {"t": today, "o": 10, "h": 8, "l": 9, "c": 11, "v": 1}
        ]}}
        closed, current, raw = parse_candle_rows(payload, now_s)
        self.assertEqual(closed, [])
        self.assertIsNone(current)
        self.assertEqual(raw, 0)

    def test_select_scan_markets_supports_unlimited_and_limited_modes(self):
        markets = [{"id": 1}, {"id": 2}, {"id": 3}]
        self.assertEqual(select_scan_markets(markets), markets)
        self.assertEqual(select_scan_markets(markets, "2"), markets[:2])

    def test_select_scan_markets_rejects_invalid_limits(self):
        with self.assertRaises(ValueError):
            select_scan_markets([{"id": 1}], "0")
        with self.assertRaises(ValueError):
            select_scan_markets([{"id": 1}], "many")

    def test_market_directory_fixture_schema(self):
        row = {
            "id": 339, "market_name": "BTC/USDT",
            "base_coin": {"symbol": "BTC"}, "quote_coin": {"symbol": "USDT"},
            "bot_order_status": {"index": 1, "name": "فعال"},
            "margin_order_status": {"index": 1, "name": "فعال"},
        }
        self.assertEqual(market_symbol(row), "BTC_USDT")
        self.assertTrue(is_active_spot(row))


if __name__ == "__main__":
    unittest.main()
