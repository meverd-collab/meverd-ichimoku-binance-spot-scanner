import unittest
from unittest.mock import patch
from ichimoku_scanner.ompfinex_spot import extract_markets, market_key, market_is_listed, market_status_label, parse_daily_rows, fetch_all_history, fetch_market_history, DAY
class OMPFinexSpotTests(unittest.TestCase):
 def setUp(self):
  self.payload={"status":"OK","data":[{"id":1,"symbol":"BTCIRR","baseCurrencyId":"BTC","quoteCurrencyId":"IRR","price":"221962000000","volume24h":"531870767436","isVisible":True,"status":"LISTED"},{"id":14,"symbol":"BTCUSDT","baseCurrencyId":"BTC","quoteCurrencyId":"USDT","price":"81974","isVisible":True,"status":"LISTED"},{"id":15,"symbol":"OLDIRR","baseCurrencyId":"OLD","quoteCurrencyId":"IRR","isVisible":False,"status":"LISTED"},{"id":16,"symbol":"OFFIRR","baseCurrencyId":"OFF","quoteCurrencyId":"IRR","isVisible":True,"status":"DELISTED"}]}
 def test_extract_markets_and_chart_symbol_mapping(self):
  rows=extract_markets(self.payload); by={market_key(x):x for x in rows}
  self.assertEqual(len(rows),4); self.assertEqual(by["BTCIRR"]["chartSymbol"],"BTCIRT"); self.assertEqual(by["BTCUSDT"]["chartSymbol"],"BTCUSDT")
 def test_only_listed_visible_markets_are_scanned(self):
  by={market_key(x):x for x in extract_markets(self.payload)}
  self.assertTrue(market_is_listed(by["BTCIRR"])); self.assertFalse(market_is_listed(by["OLDIRR"])); self.assertFalse(market_is_listed(by["OFFIRR"]))
  self.assertEqual(market_status_label(by["OLDIRR"]),"LISTED_NOT_VISIBLE")
 def test_rejects_bad_market_response(self):
  with self.assertRaises(RuntimeError): extract_markets({"status":"ERROR","data":[]})
  with self.assertRaises(RuntimeError): extract_markets({"status":"OK","data":{}})
 def test_parse_history_separates_closed_and_forming_bar(self):
  now=1_800_000_000; today=now//DAY*DAY; p={"s":"ok","t":[today-DAY,today],"o":["10","11"],"h":["12","13"],"l":["9","10"],"c":["11","12"],"v":["5","6"]}
  closed,current,raw=parse_daily_rows(p,now); self.assertEqual(len(closed),1); self.assertEqual(closed[0][0],today-DAY); self.assertEqual(current[0],today); self.assertEqual(raw,2)
 def test_history_no_data(self):
  with patch("ichimoku_scanner.ompfinex_spot.get_json",return_value={"s":"no_data"}):
   p,n=fetch_all_history("BTCIRT",1_800_000_000)
  self.assertEqual(n,0); self.assertEqual(p["t"],[])
 def test_history_request_uses_daily_chart_symbol(self):
  p={"s":"ok","t":[],"o":[],"h":[],"l":[],"c":[],"v":[]}
  with patch("ichimoku_scanner.ompfinex_spot.get_json",return_value=p) as mocked: fetch_all_history("BTCIRT",1_800_000_000)
  self.assertTrue(mocked.call_args.args[0].endswith("/v2/udf/real/history")); self.assertEqual(mocked.call_args.args[1]["symbol"],"BTCIRT"); self.assertEqual(mocked.call_args.args[1]["resolution"],"1D")
 def test_irr_chart_prices_scaled_to_rial(self):
  now=1_800_000_000; today=now//DAY*DAY; p={"s":"ok","t":[today-(200-i)*DAY for i in range(200)]+[today],"o":["10"]*200+["11"],"h":["12"]*200+["13"],"l":["9"]*200+["10"],"c":["11"]*200+["12"],"v":["5"]*201}
  m=extract_markets(self.payload)[0]
  with patch("ichimoku_scanner.ompfinex_spot.fetch_all_history",return_value=(p,1)):
   with patch("ichimoku_scanner.ompfinex_spot.analyze_symbol",return_value={"data_status":"ANALYZED"}) as analyze: fetch_market_history(m,now)
  self.assertIsNotNone(analyze.call_args); candles=analyze.call_args.args[1]; self.assertEqual(len(candles),201); self.assertEqual(candles[0].open,100); self.assertEqual(candles[0].close,110); self.assertEqual(candles[-1].open,110)
 def test_missing_forming_bar_uses_live_market_price_snapshot(self):
  now=1_800_000_000; today=now//DAY*DAY
  p={"s":"ok","t":[today-(200-i)*DAY for i in range(200)],"o":["10"]*200,"h":["12"]*200,"l":["9"]*200,"c":["11"]*200,"v":["5"]*200}
  m=extract_markets(self.payload)[0]
  with patch("ichimoku_scanner.ompfinex_spot.fetch_all_history",return_value=(p,1)):
   with patch("ichimoku_scanner.ompfinex_spot.analyze_symbol",return_value={"data_status":"ANALYZED"}) as analyze:
    outcome=fetch_market_history(m,now)
  candles=analyze.call_args.args[1]
  self.assertEqual(outcome["status"],"ANALYZED")
  self.assertEqual(outcome["entry_reference"],"LIVE_MARKET_PRICE_SNAPSHOT")
  self.assertEqual(candles[-1].open,float(m["price"]))
  self.assertEqual(candles[-1].high,candles[-1].low)
 def test_missing_forming_bar_and_invalid_ticker_price_stays_unanalyzed(self):
  now=1_800_000_000; today=now//DAY*DAY
  p={"s":"ok","t":[today-(200-i)*DAY for i in range(200)],"o":["10"]*200,"h":["12"]*200,"l":["9"]*200,"c":["11"]*200,"v":["5"]*200}
  m=dict(extract_markets(self.payload)[0]); m["price"]="0"
  with patch("ichimoku_scanner.ompfinex_spot.fetch_all_history",return_value=(p,1)):
   outcome=fetch_market_history(m,now)
  self.assertEqual(outcome["status"],"NO_CURRENT_BAR")
  self.assertEqual(outcome["entry_reference"],"UNAVAILABLE")
  self.assertIsNone(outcome["result"])
 def test_usdt_chart_prices_not_scaled(self):
  now=1_800_000_000; today=now//DAY*DAY; p={"s":"ok","t":[today-(200-i)*DAY for i in range(200)]+[today],"o":["10"]*200+["11"],"h":["12"]*200+["13"],"l":["9"]*200+["10"],"c":["11"]*200+["12"],"v":["5"]*201}
  m=extract_markets(self.payload)[1]
  with patch("ichimoku_scanner.ompfinex_spot.fetch_all_history",return_value=(p,1)):
   with patch("ichimoku_scanner.ompfinex_spot.analyze_symbol",return_value={"data_status":"ANALYZED"}) as analyze: fetch_market_history(m,now)
  self.assertIsNotNone(analyze.call_args); candles=analyze.call_args.args[1]; self.assertEqual(len(candles),201); self.assertEqual(candles[0].open,10); self.assertEqual(candles[0].close,11)
if __name__=="__main__": unittest.main()
