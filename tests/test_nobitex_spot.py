import unittest
from unittest.mock import patch

from ichimoku_scanner.nobitex_spot import (
    extract_markets, market_key, market_is_listed, market_status_label,
    parse_daily_rows, fetch_all_history, DAY,
)


class NobitexSpotTests(unittest.TestCase):
    def test_extract_markets_and_legacy_rls_chart_symbol(self):
        payload = {"status": "ok", "stats": {
            "btc-rls": {"isClosed": False, "latest": "100"},
            "btc-usdt": {"isClosed": True},
            "eth-usdt": {"isClosed": False},
            "global": {"isClosed": False},
        }}
        rows = extract_markets(payload)
        self.assertEqual(len(rows), 3)
        by_key = {x["source_key"]: x for x in rows}
        self.assertEqual(market_key(by_key["btc-rls"]), "BTCIRT")
        self.assertEqual(market_key(by_key["eth-usdt"]), "ETHUSDT")
        self.assertTrue(market_is_listed(by_key["btc-rls"]))
        self.assertFalse(market_is_listed(by_key["btc-usdt"]))

    def test_missing_is_closed_is_not_assumed_open(self):
        row = extract_markets({"status": "ok", "stats": {"abc-usdt": {}}})[0]
        self.assertFalse(market_is_listed(row))
        self.assertEqual(market_status_label(row), "STATUS_NOT_EXPOSED")

    def test_rejects_bad_market_stats(self):
        with self.assertRaises(RuntimeError):
            extract_markets({"status": "error", "stats": {}})

    def test_parse_history_separates_closed_and_forming_bar(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        yesterday = today - DAY
        payload = {"s": "ok", "t": [yesterday, today],
                   "o": ["10", "11"], "h": ["12", "13"],
                   "l": ["9", "10"], "c": ["11", "12"], "v": ["5", "6"]}
        closed, current, raw = parse_daily_rows(payload, now_s)
        self.assertEqual(len(closed), 1)
        self.assertEqual(closed[0][0], yesterday)
        self.assertEqual(current[0], today)
        self.assertEqual(raw, 2)

    def test_history_pagination_merges_pages_and_stops_on_short_page(self):
        page1 = {"s": "ok", "t": list(range(500)), "o": [1]*500,
                 "h": [2]*500, "l": [0.5]*500, "c": [1.5]*500, "v": [3]*500}
        page2 = {"s": "ok", "t": [500], "o": [1], "h": [2],
                 "l": [0.5], "c": [1.5], "v": [3]}
        with patch("ichimoku_scanner.nobitex_spot.get_json", side_effect=[page1, page2]) as mocked:
            payload, pages = fetch_all_history("BTCIRT", 2_000_000_000)
        self.assertEqual(pages, 2)
        self.assertEqual(len(payload["t"]), 501)
        self.assertEqual(mocked.call_count, 2)

    def test_history_no_data_on_first_page(self):
        with patch("ichimoku_scanner.nobitex_spot.get_json", return_value={"s": "no_data"}):
            payload, pages = fetch_all_history("XYZUSDT", 2_000_000_000)
        self.assertEqual(pages, 0)
        self.assertEqual(payload["t"], [])


if __name__ == "__main__":
    unittest.main()
