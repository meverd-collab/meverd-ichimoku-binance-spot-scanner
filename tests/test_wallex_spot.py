import unittest

from ichimoku_scanner.wallex_spot import (
    extract_markets, market_key, market_is_listed, market_status_label,
    parse_daily_rows, DAY,
)


class WallexSpotTests(unittest.TestCase):
    def test_extract_markets_from_documented_symbols_mapping(self):
        payload = {"success": True, "result": {"symbols": {
            "BTCUSDT": {"baseAsset": "BTC", "quoteAsset": "USDT"},
            "BTCTMN": {"symbol": "BTCTMN", "baseAsset": "BTC", "quoteAsset": "TMN"},
        }}}
        rows = extract_markets(payload)
        self.assertEqual(len(rows), 2)
        self.assertEqual({market_key(x) for x in rows}, {"BTCUSDT", "BTCTMN"})

    def test_extract_markets_rejects_unsuccessful_payload(self):
        with self.assertRaises(RuntimeError):
            extract_markets({"success": False, "result": {"symbols": {}}})

    def test_market_status_respects_explicit_flags_and_keeps_undocumented_status(self):
        self.assertTrue(market_is_listed({"symbol": "BTCUSDT", "status": "TRADING"}))
        self.assertFalse(market_is_listed({"symbol": "ABCUSDT", "status": "SUSPENDED"}))
        self.assertTrue(market_is_listed({"symbol": "ETHUSDT"}))
        self.assertEqual(market_status_label({"symbol": "ETHUSDT"}), "LISTED_STATUS_NOT_EXPOSED")

    def test_parse_daily_history_splits_closed_and_forming_bar(self):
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

    def test_parse_daily_history_deduplicates_and_drops_invalid_rows(self):
        now_s = 1_800_000_000
        today = (now_s // DAY) * DAY
        payload = {"s": "ok", "t": [today, today, today + DAY],
                   "o": ["10", "11", "12"], "h": ["12", "13", "11"],
                   "l": ["9", "10", "10"], "c": ["11", "12", "12"], "v": ["1", "2", "3"]}
        closed, current, raw = parse_daily_rows(payload, now_s)
        self.assertEqual(raw, 1)
        self.assertEqual(current[1], 11.0)

    def test_parse_daily_history_rejects_non_ok_status(self):
        with self.assertRaises(RuntimeError):
            parse_daily_rows({"s": "no_data"}, 1_800_000_000)


if __name__ == "__main__":
    unittest.main()
