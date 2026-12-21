import unittest
from ichimoku_scanner.bitpin_spot import extract_markets, is_active_spot, market_symbol, parse_candle_rows, DAY

class BitpinSpotTests(unittest.TestCase):
    def test_extract_markets_accepts_documented_list(self):
        rows=[{"symbol":"BTC_IRT","base":"BTC","quote":"IRT"}]
        self.assertEqual(extract_markets(rows),rows)

    def test_extract_markets_accepts_results_wrapper(self):
        rows=[{"symbol":"BTC_IRT"}]
        self.assertEqual(extract_markets({"results":rows}),rows)

    def test_active_market_filter(self):
        self.assertTrue(is_active_spot({"tradable":True,"suspended":False}))
        self.assertTrue(is_active_spot({"tradable":True}))
        self.assertFalse(is_active_spot({"tradable":False,"suspended":False}))
        self.assertFalse(is_active_spot({"tradable":True,"suspended":True}))
        self.assertFalse(is_active_spot({"suspended":False}))

    def test_market_symbol_normalization(self):
        self.assertEqual(market_symbol({"symbol":" btc_irt "}),"BTC_IRT")

    def test_documented_candle_objects_split_closed_and_current(self):
        now_ms=1_800_000_000_000
        today=(now_ms//1000//DAY)*DAY
        payload=[
          {"open":10,"high":12,"low":9,"close":11,"volume":"5","time":(today-DAY)*1000,"ts":today-DAY,"resolution":"1d"},
          {"open":11,"high":13,"low":10,"close":12,"volume":"6","time":today*1000,"ts":today,"resolution":"1d"}]
        closed,current,raw=parse_candle_rows(payload,now_ms)
        self.assertEqual(len(closed),1)
        self.assertEqual(closed[0][0],(today-DAY)*1000)
        self.assertIsNotNone(current)
        self.assertEqual(current[0],today*1000)
        self.assertEqual(raw,2)

    def test_seconds_timestamp_is_supported(self):
        now_ms=1_800_000_000_000
        today=(now_ms//1000//DAY)*DAY
        payload=[{"open":10,"high":12,"low":9,"close":11,"volume":5,"ts":today,"resolution":"1d"}]
        closed,current,raw=parse_candle_rows(payload,now_ms)
        self.assertEqual(closed,[])
        self.assertIsNotNone(current)
        self.assertEqual(current[0],today*1000)
        self.assertEqual(raw,1)

    def test_invalid_ohlc_rows_are_dropped(self):
        now_ms=1_800_000_000_000
        today=(now_ms//1000//DAY)*DAY
        payload=[{"open":10,"high":8,"low":9,"close":11,"volume":1,"time":today*1000}]
        closed,current,raw=parse_candle_rows(payload,now_ms)
        self.assertEqual(closed,[])
        self.assertIsNone(current)
        self.assertEqual(raw,0)

    def test_ccxt_style_rows_are_supported(self):
        now_ms=1_800_000_000_000
        today=(now_ms//1000//DAY)*DAY
        closed,current,raw=parse_candle_rows([[today*1000,10,12,9,11,5]],now_ms)
        self.assertEqual(closed,[])
        self.assertIsNotNone(current)
        self.assertEqual(raw,1)

if __name__=="__main__":
    unittest.main()
