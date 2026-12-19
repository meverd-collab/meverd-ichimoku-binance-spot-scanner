import unittest
from ichimoku_scanner.engine import Candle, _ema, _wilder_atr, _resolve, analyze_symbol

class EngineTests(unittest.TestCase):
    def test_ema_uses_sma_seed(self):
        values=[1.0,2.0,3.0,4.0,5.0]
        result=_ema(values,3)
        self.assertIsNone(result[1])
        self.assertAlmostEqual(result[2],2.0)
        self.assertAlmostEqual(result[3],3.0)

    def test_atr_wilder_seed_and_update(self):
        h=[11.0,12.0,13.0,14.0]
        l=[9.0,10.0,11.0,12.0]
        c=[10.0,11.0,12.0,13.0]
        result=_wilder_atr(h,l,c,3)
        self.assertEqual(result[0],0.0)
        self.assertAlmostEqual(result[2],2.0)
        self.assertAlmostEqual(result[3],2.0)

    def test_resolve_sl_wins_same_candle_tie(self):
        bars=[
            Candle(0,100,101,99,100),
            Candle(1,100,110,90,100),
            Candle(2,100,101,99,100),
            Candle(3,100,130,70,100),
        ]
        result,index=_resolve(1,"BUY",95,105,bars)
        self.assertEqual((result,index),(-1,1))

    def test_resolve_ignores_forming_last_candle(self):
        bars=[
            Candle(0,100,101,99,100),
            Candle(1,100,101,99,100),
            Candle(2,100,101,99,100),
            Candle(3,100,130,70,100),
        ]
        result,index=_resolve(1,"BUY",95,105,bars)
        self.assertEqual((result,index),(0,None))

    def _sample_bars(self, closed_count):
        bars=[]
        previous=100.0
        for i in range(closed_count+1):
            close=100.0+i*0.08+((i%11)-5)*0.03
            op=previous
            bars.append(Candle(i*86400000,op,max(op,close)+1.0,min(op,close)-1.0,
                               close,1.0,(i+1)*86400000-1))
            previous=close
        return bars

    def test_analyzer_accepts_1000_closed_plus_current(self):
        result=analyze_symbol("TESTUSDT",self._sample_bars(1000))
        self.assertEqual(result["data_status"],"ANALYZED")
        self.assertEqual(result["closed_bars"],1000)
        self.assertEqual(result["closed_bars_used"],1000)
        self.assertEqual(len(result["categories"]),28)
        self.assertIn("signals",result)

    def test_analyzer_accepts_short_history_after_warmup(self):
        result=analyze_symbol("NEWUSDT",self._sample_bars(203))
        self.assertEqual(result["data_status"],"ANALYZED")
        self.assertEqual(result["closed_bars"],203)
        self.assertEqual(len(result["categories"]),28)

    def test_analyzer_marks_200_to_202_as_warmup_only(self):
        for count in (200,201,202):
            with self.subTest(closed_bars=count):
                result=analyze_symbol("NEWUSDT",self._sample_bars(count))
                self.assertEqual(result["data_status"],"WARMUP_ONLY")
                self.assertEqual(result["closed_bars_used"],count)
                self.assertEqual(len(result["categories"]),28)
                self.assertTrue(all(x["all_stats"]["win_rate"] is None for x in result["categories"]))
                self.assertEqual(result["qualified_count"],0)

    def test_analyzer_rejects_fewer_than_200_closed_bars(self):
        with self.assertRaises(ValueError):
            analyze_symbol("NEWUSDT",self._sample_bars(199))

    def test_analyzer_accepts_2000_closed_plus_current(self):
        result=analyze_symbol("TESTUSDT",self._sample_bars(2000))
        self.assertEqual(result["data_status"],"ANALYZED")
        self.assertEqual(result["closed_bars"],2000)
        self.assertEqual(result["closed_bars_used"],2000)
        self.assertEqual(len(result["categories"]),28)
        self.assertIn("signals",result)

    def test_analyzer_rejects_more_than_2000_closed_bars(self):
        with self.assertRaises(ValueError):
            analyze_symbol("TESTUSDT",self._sample_bars(2001))

if __name__=="__main__":
    unittest.main()
