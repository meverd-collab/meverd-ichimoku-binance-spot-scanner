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

    def test_analyzer_requires_1000_closed_plus_current(self):
        bars=[]
        previous=100.0
        for i in range(1001):
            close=100.0+i*0.08+((i%11)-5)*0.03
            op=previous
            bars.append(Candle(i*86400000,op,max(op,close)+1.0,min(op,close)-1.0,close,1.0,(i+1)*86400000-1))
            previous=close
        result=analyze_symbol("TESTUSDT",bars)
        self.assertEqual(result["closed_bars"],1000)
        self.assertEqual(len(result["categories"]),28)
        self.assertIn("signals",result)
        with self.assertRaises(ValueError):
            analyze_symbol("TESTUSDT",bars[:-1])

if __name__=="__main__":
    unittest.main()
