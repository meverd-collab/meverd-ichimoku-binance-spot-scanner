import unittest
from unittest.mock import patch
from datetime import datetime, timezone
from ichimoku_scanner.gate_eu import build_pair_index, is_tradable

class GateEUTests(unittest.TestCase):
    def test_only_tradable_pairs_are_active(self):
        self.assertTrue(is_tradable({"trade_status":"tradable"}))
        for status in ("buyable","sellable","untradable",None):
            self.assertFalse(is_tradable({"trade_status":status}))
    def test_quote_priority_and_all_pairs_are_preserved(self):
        pairs=[
          {"id":"BTC_ETH","base":"BTC","quote":"ETH","trade_status":"tradable"},
          {"id":"BTC_USDC","base":"BTC","quote":"USDC","trade_status":"tradable"},
          {"id":"BTC_USDT","base":"BTC","quote":"USDT","trade_status":"tradable"},
          {"id":"OLD_USDT","base":"OLD","quote":"USDT","trade_status":"untradable"}]
        selected,all_by_base,active_by_base=build_pair_index(pairs)
        self.assertEqual(selected["BTC"]["id"],"BTC_USDT")
        self.assertEqual(len(active_by_base["BTC"]),3)
        self.assertEqual(len(all_by_base["OLD"]),1)
        self.assertNotIn("OLD",selected)

if __name__=="__main__": unittest.main()
