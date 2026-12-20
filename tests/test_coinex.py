import io
import json
import unittest
import urllib.error
from unittest.mock import patch

from ichimoku_scanner.coinex import (
    build_market_diagnostics, build_spot_market_index, coinex_http_json, is_active_spot_market, normalize_v1_market_info,
)


class CoinExMarketDiscoveryTests(unittest.TestCase):
    def setUp(self):
        self.markets = [
            {"market": "ABCETH", "base_ccy": "ABC", "quote_ccy": "ETH", "status": "online"},
            {"market": "ABCUSDC", "base_ccy": "ABC", "quote_ccy": "USDC", "status": "online"},
            {"market": "ABCUSDT", "base_ccy": "ABC", "quote_ccy": "USDT", "status": "online"},
            {"market": "OLDUSDT", "base_ccy": "OLD", "quote_ccy": "USDT", "status": "offline"},
        ]

    def test_selects_preferred_quote_and_keeps_all_online_pairs(self):
        selected, all_by_base, active_by_base = build_spot_market_index(self.markets)
        self.assertEqual(selected["ABC"]["market"], "ABCUSDT")
        self.assertEqual(len(active_by_base["ABC"]), 3)
        self.assertEqual(len(all_by_base["OLD"]), 1)
        self.assertNotIn("OLD", selected)

    def test_diagnosis_distinguishes_active_inactive_and_unlisted(self):
        records = [("ABC", "tabdil"), ("OLD", "Kif pol"), ("MISS", "Aban Teter")]
        rows, pairs = build_market_diagnostics(records, self.markets)
        self.assertEqual([row[2] for row in rows], [
            "ACTIVE_SPOT_FOUND", "BASE_LISTED_NO_ACTIVE_SPOT", "BASE_NOT_LISTED"
        ])
        self.assertEqual(rows[0][3:5], ["ABCUSDT", "USDT"])
        self.assertEqual(len(pairs), 3)

    def test_only_online_is_active(self):
        self.assertTrue(is_active_spot_market({"status": "online"}))
        self.assertFalse(is_active_spot_market({"status": "offline"}))
        self.assertFalse(is_active_spot_market({"status": "unknown"}))


    def test_http_503_is_retried_and_then_succeeds(self):
        class FakeResponse:
            def __enter__(self):
                return self
            def __exit__(self, *args):
                return False
            def read(self):
                return json.dumps({"code": 0, "data": [{"market": "BTCUSDT"}]}).encode()

        temporary = urllib.error.HTTPError(
            "https://api.coinex.com/v2/spot/market", 503,
            "Service Unavailable", {}, io.BytesIO(b"temporary gateway issue")
        )
        with patch("ichimoku_scanner.coinex.urllib.request.urlopen",
                   side_effect=[temporary, FakeResponse()]) as mocked, \
             patch("ichimoku_scanner.coinex.time.sleep"):
            result = coinex_http_json("/spot/market")
        self.assertEqual(result, [{"market": "BTCUSDT"}])
        self.assertEqual(mocked.call_count, 2)


    def test_v1_fallback_keeps_market_status_unconfirmed(self):
        markets = normalize_v1_market_info({
            "BTCUSDT": {"trading_name": "BTC", "pricing_name": "USDT"},
            "ETHUSDC": {"trading_name": "ETH", "pricing_name": "USDC"},
        })
        rows, pairs = build_market_diagnostics(
            [("BTC", "tabdil"), ("ETH", "Kif pol")], markets
        )
        self.assertEqual([row[2] for row in rows], [
            "MARKET_STATUS_UNCONFIRMED", "MARKET_STATUS_UNCONFIRMED"
        ])
        self.assertEqual(len(pairs), 0)


if __name__ == "__main__":
    unittest.main()
