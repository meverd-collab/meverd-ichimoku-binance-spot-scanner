import unittest
import io
import urllib.error
from unittest.mock import patch
from ichimoku_scanner.bit24_spot_8h import BAR_SECONDS, parse_candle_rows, probe_resolution, fetch_all_history, get_json

class Bit24EightHourTests(unittest.TestCase):
    def test_http_validation_body_is_preserved_in_error(self):
        error = urllib.error.HTTPError(
            "https://pro.bit24.cash/api/v3/markets/ohclv", 422,
            "Unprocessable Entity", {}, io.BytesIO(b'{"message":"unsupported resolution"}')
        )
        with patch("ichimoku_scanner.bit24_spot_8h.urllib.request.urlopen", side_effect=error):
            with self.assertRaisesRegex(RuntimeError, "unsupported resolution"):
                get_json("https://pro.bit24.cash/api/v3/markets/ohclv", {"resolution":"480"}, retries=1)
    def test_parse_closed_and_current_8h_bars(self):
        now=1_800_000_000
        current=(now//BAR_SECONDS)*BAR_SECONDS
        rows=[{"t":current-2*BAR_SECONDS,"o":10,"h":12,"l":9,"c":11,"v":1},
              {"t":current-BAR_SECONDS,"o":11,"h":13,"l":10,"c":12,"v":2},
              {"t":current,"o":12,"h":14,"l":11,"c":13,"v":3}]
        closed,forming,raw=parse_candle_rows({"success":True,"data":{"results":rows}},now)
        self.assertEqual(len(closed),2)
        self.assertEqual(forming[0],current)
        self.assertEqual(raw,3)
    def test_parse_does_not_assume_daily_closure(self):
        now=1_800_000_000
        start=(now//BAR_SECONDS)*BAR_SECONDS
        rows=[{"t":start-BAR_SECONDS,"o":10,"h":12,"l":9,"c":11}]
        closed,forming,_=parse_candle_rows({"data":{"results":rows}},now)
        self.assertEqual(len(closed),1)
        self.assertIsNone(forming)
    def test_resolution_probe_requires_8h_timestamp_spacing(self):
        now=1_800_000_000
        def fake(_url,params):
            step=BAR_SECONDS if params["resolution"]=="480" else 3600
            end=(now//BAR_SECONDS)*BAR_SECONDS
            return {"data":{"results":[{"t":end-2*step},{"t":end-step},{"t":end}]}}
        with patch("ichimoku_scanner.bit24_spot_8h.get_json",side_effect=fake):
            resolution,_=probe_resolution("BTC","IRT",now)
        self.assertEqual(resolution,"480")
    def test_5000_bar_engine_limit_is_explicit(self):
        from ichimoku_scanner.engine import Candle, analyze_symbol
        bars=[]; prev=100.0
        for i in range(5001):
            close=100+i*.01+(i%9)*.02
            bars.append(Candle(i*BAR_SECONDS*1000,prev,max(prev,close)+1,min(prev,close)-1,close,1,(i+1)*BAR_SECONDS*1000-1))
            prev=close
        result=analyze_symbol("BTC_IRT",bars,max_closed_bars=5000)
        self.assertEqual(result["closed_bars_used"],5000)
        self.assertTrue(result["history_capped_at_requested_limit"])
        with self.assertRaises(ValueError): analyze_symbol("BTC_IRT",bars+[bars[-1]],max_closed_bars=5000)

if __name__=="__main__": unittest.main()
