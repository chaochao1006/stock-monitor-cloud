import unittest
import pandas as pd
from bullish_ob import Block
from ob_monitor import replay


class TrackingTests(unittest.TestCase):
    def simulate(self, prices, levels=(), common=False, cutoff='2026-01-01', breaks=None):
        frame=pd.DataFrame([(11,12,10,11)]+prices, columns=['Open','High','Low','Close'],
                           index=pd.bdate_range('2026-01-02',periods=len(prices)+1))
        blocks=[('Swing',Block(10,8,1,0))]
        if common:
            blocks.append(('Internal',Block(10,9,1,0)))
        t={'visible':[blocks for _ in frame.index], 'lows':[list(levels)]+[[] for _ in prices],
           'breaks':breaks or {}}
        return replay('TEST',frame,t,cutoff)

    def test_no_timeout_no_duplicate_even_with_history_cutoff(self):
        rows,events=self.simulate([(10,11,9,10)]*180,cutoff='2026-07-01')
        self.assertEqual(rows[0]['days'],180)
        self.assertEqual(events,[])
        self.assertEqual(len(self.simulate([(10,11,9,10)]*20)[1]),1)

    def test_sweep_then_confirmation(self):
        rows,ev=self.simulate([(10,10,8.8,9.5),(9.5,10.5,9,10.3),(10.3,11,10,10.5)],
                              [('EQL',9)],breaks={3:'CHoCH'})
        self.assertEqual([x['signal'] for x in ev],['Swing OB回踩、扫荡完成','扫荡后反弹确认','结构转强'])
        self.assertEqual(rows[0]['state'],'结构转强')

    def test_breach_and_independent_exits(self):
        rows,ev=self.simulate([(10,10,9,9.6),(9.6,12,8,10.5)],common=True)
        self.assertEqual([r['kind'] for r in rows],['Swing'])
        self.assertEqual(next(x for x in ev if x['kind']=='Internal')['reason'],'跌破下沿')
        self.assertTrue(all('双重OB共振' in x['signal'] for x in ev))

    def test_target_and_reentry(self):
        rows,ev=self.simulate([(10,11.1,9,10.99),(11,12,10.5,11),(11,11,9,10)])
        self.assertEqual(ev[0]['reason'],'反弹达标')
        self.assertEqual(rows[0]['days'],1)
        self.assertEqual(len(ev),2)

    def test_breakdown_overrides_rally(self):
        rows,ev=self.simulate([(10,10,9,9.5),(9.5,12,7.99,12)])
        self.assertFalse(rows)
        self.assertEqual(ev[0]['reason'],'跌破下沿')

    def test_no_reclaim_no_sweep(self):
        rows,_=self.simulate([(10,10,8.5,8.9)],[('Swing Low',9)])
        self.assertEqual(rows[0]['state'],'跌破前低未收回')
