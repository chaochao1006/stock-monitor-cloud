import unittest
import pandas as pd
from scripts import volume_surge as v


class SurgeTest(unittest.TestCase):
    def test_thresholds(self):
        a = pd.DataFrame(dict(open=100.,close=100.,high=110.,low=90.,volume=100.),
                         index=pd.bdate_range("2025-01-01",periods=251))
        day,prev=a.index[-1],a.index[-2]
        def hit(cap=5e9):
            return v.signal("EX",cap,a,day,prev)
        a.loc[day,["close","high","volume"]]=[115,200,300]
        self.assertIsNone(hit())
        a.loc[day,"close"]=115.01
        self.assertEqual(hit()["category"],"中位爆量")
        self.assertEqual(hit()["position_pct"],50)
        self.assertIsNone(hit(5e9-1))
        a.loc[day,"volume"]=299
        self.assertIsNone(hit())
        a.loc[day,"volume"]=300
        a.loc[prev,"volume"]=0
        self.assertIsNone(hit())

    def test_categories(self):
        self.assertEqual([v.category(x) for x in (.35,.35001,.70,.701)],
                         ["低位爆量","中位爆量","中位爆量","高位爆量"])

    def test_history(self):
        def row(day,s="ABC"):
            return dict(data_date=day,ticker=s,volume_multiple20=4)
        old=[row("2026-09-21"),row("2026-09-22"),row("2026-12-21")]
        new=[row("2026-12-21","DEF")]
        for _ in range(2):
            old=v.merge(old,new,"2026-09-22","2026-12-21",{})
            self.assertEqual(old,new+[row("2026-09-22")])

    def test_pool(self):
        def row(ticker,typ,spec):
            return {"d":[ticker,ticker,"NYSE",typ,spec,5e9,1,0,0,1,1,1,"USD","US"]}
        self.assertEqual(set(v.universe({"data":[row("A","stock",["common"]),
            row("B","dr",["depositary"]),row("C","stock",["preferred"]),
            row("D","fund",["etf"]),row("E","warrant",[])]})),{"A","B"})

