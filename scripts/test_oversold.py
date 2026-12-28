import unittest
from unittest.mock import patch
import numpy as np
import pandas as pd
import oversold as wt


class OversoldTests(unittest.TestCase):
    def test_rolling_six_months(self):
        self.assertEqual(wt.history_start('2026-12-24'), '2026-06-24')
        self.assertEqual(wt.history_start('2027-01-04'), '2026-07-04')
        self.assertEqual(wt.history_start('2024-08-31'), '2024-02-29')

    def test_boundaries(self):
        self.assertEqual([wt.zone(x) for x in [-52.99,-53,-59.99,-60,-69.99,-70]], [0,1,1,2,2,3])

    def test_bull_waits_for_right_side_and_needs_lower_price(self):
        osc = np.zeros(24)
        osc[7],osc[18] = -70,-45
        low = np.full(24,10.)
        low[18] = 9.
        self.assertFalse(wt.bulls(osc[:-1], low[:-1]))
        self.assertEqual(wt.bulls(osc,low),{23:18})
        low[18]=11.
        self.assertFalse(wt.bulls(osc,low))

    def test_events_and_current_are_separate(self):
        index=pd.bdate_range('2026-10-01',periods=45)
        frame=pd.DataFrame(dict(High=11.,Low=9.,Close=10.,Volume=100.),index=index)
        wave=np.zeros(45)
        wave[-6:]=[-54,-56,-62,-71,-59,-57]
        green=np.zeros(45,dtype=bool)
        green[-2]=True
        with patch.object(wt,'wave',return_value=(wave,wave-1,green)):
            hits,r=wt.analyze('TEST',frame,str(index[-1].date()),'2026-10-01')
        self.assertEqual([x['signal'] for x in hits],['一般超跌','深度超跌','极度超跌','绿叉'])
        self.assertEqual(r['zone'],'一般超跌')
        self.assertEqual(r['signal'],'')
        self.assertIn('触及布林下轨 +1',r['score_reason'])
        self.assertEqual(r['score'],5)
        with self.assertRaises(ValueError):
            wt.analyze('TEST',frame.iloc[:-1],str(index[-1].date()),'2026-10-01')
