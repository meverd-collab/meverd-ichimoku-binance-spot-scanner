import unittest

from ichimoku_scanner.tabdeal_spot import (
    extract_markets, is_active_spot, market_key, parse_daily_rows, build_existing_list_mapping, DAY,
)


class TabdealSpotTests(unittest.TestCase):
    def test_extract_markets_accepts_documented_list(self):
        rows = [{"symbol": "BTCIRT"}]
        self.assertEqual(extract_markets(rows), rows)

    def test_extract_markets_accepts_wrapped_symbols(self):
        rows = [{"symbol": "BTCIRT"}]
        self.assertEqual(extract_markets({"symbols": rows}), rows)

    def test_only_trading_spot_markets_are_active(self):
        self.assertTrue(is_active_spot({"status": "TRADING", "isSpotTradingAllowed": True}))
        self.assertFalse(is_active_spot({"status": "BREAK", "isSpotTradingAllowed": True}))
        self.assertFalse(is_active_spot({"status": "TRADING", "isSpotTradingAllowed": False}))
        self.assertFalse(is_active_spot({"status": "TRADING"}))

    def test_existing_input_list_is_mapped_without_limiting_full_universe(self):
        markets = [
            {"baseAsset": "BTC", "tabdealSymbol": "BTC_IRT"},
            {"baseAsset": "BTC", "tabdealSymbol": "BTC_USDT"},
            {"baseAsset": "ETH", "tabdealSymbol": "ETH_IRT"},
        ]
        rows = build_existing_list_mapping(["BTC", "XRP"], markets)
        self.assertEqual(rows[0], ["BTC", "ACTIVE_MARKET_FOUND", 2, "BTC_IRT; BTC_USDT"])
        self.assertEqual(rows[1], ["XRP", "NO_ACTIVE_MARKET", 0, ""])

    def test_market_key_prefers_tabdeal_symbol(self):
        self.assertEqual(market_key({"tabdealSymbol": "BTC_IRT", "symbol": "BTCIRT"}), "BTC_IRT")

    def test_daily_rows_separate_closed_and_forming_bar(self):
        now_ms = 1_800_000_000_000
        now_s = now_ms // 1000
        today_open = (now_s // DAY) * DAY
        yesterday = today_open - DAY
        payload = {"data": [
            {"time": yesterday, "open": "10", "high": "12", "low": "9", "close": "11", "volume": "5"},
            {"time": today_open, "open": "11", "high": "13", "low": "10", "close": "12", "volume": "6"},
        ]}
        closed, current, raw = parse_daily_rows(payload, now_ms)
        self.assertEqual(len(closed), 1)
        self.assertEqual(closed[0][0], yesterday)
        self.assertIsNotNone(current)
        self.assertEqual(current[0], today_open)
        self.assertEqual(raw, 2)

    def test_daily_rows_drop_invalid_ohlc(self):
        now_ms = 1_800_000_000_000
        today_open = (now_ms // 1000 // DAY) * DAY
        payload = {"data": [
            {"time": today_open, "open": "10", "high": "8", "low": "9", "close": "11", "volume": "1"},
        ]}
        closed, current, raw = parse_daily_rows(payload, now_ms)
        self.assertEqual(closed, [])
        self.assertIsNone(current)
        self.assertEqual(raw, 0)


if __name__ == "__main__":
    unittest.main()
