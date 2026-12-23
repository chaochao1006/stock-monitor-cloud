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

    def test_only_exclude_verified_subthreshold_volume(self):
        dates = pd.bdate_range(end="2026-12-22", periods=21)
        stamp = dates.tz_localize("America/New_York") + pd.Timedelta(hours=16)
        schedule = pd.DataFrame({"market_close":stamp.tz_convert("UTC")},index=dates)
        times = [int(t.timestamp()) for t in stamp]
        volumes = [100]*20+[299]
        meta = dict(regularMarketTime=times[-1], regularMarketVolume=299,
                    dataGranularity="1d", exchangeTimezoneName="America/New_York")
        block = dict(meta=meta,timestamp=times,indicators={"quote":[{"volume":volumes}]})
        def excluded():
            return v.below_volume_threshold(block,"2026-12-22",schedule)
        self.assertTrue(excluded())
        meta["regularMarketTime"]=times[-2]
        self.assertFalse(excluded())
        meta["regularMarketTime"]=times[-1]
        volumes[-1]=300
        self.assertFalse(excluded())
        meta["regularMarketVolume"]=300
        self.assertFalse(excluded())
        volumes[-1]=meta["regularMarketVolume"]=100
        times.pop(0)
        self.assertFalse(excluded())

    def test_pool(self):
        def row(ticker,typ,spec):
            return {"d":[ticker,ticker,"NYSE",typ,spec,5e9,1,0,0,1,1,1,"USD","US"]}
        self.assertEqual(set(v.universe({"data":[row("A","stock",["common"]),
            row("B","dr",["depositary"]),row("C","stock",["preferred"]),
            row("D","fund",["etf"]),row("E","warrant",[])]})),{"A","B"})

