import datetime as dt
import importlib.util
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from streamlit.testing.v1 import AppTest
import streamlit as st

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location('short_risk_tables', ROOT/'scripts'/'short-risk.py')
risk = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = risk
spec.loader.exec_module(risk)


class ShortRiskTableTests(unittest.TestCase):
    def test_closed_session_matches_supertrend(self):
        for stamp, expected in [
            ('2026-12-24T13:14:59-05:00','2026-12-23'),
            ('2026-12-24T13:15:00-05:00','2026-12-24'),
            ('2026-12-25T18:00:00-05:00','2026-12-24'),
            ('2026-12-27T22:00:00-05:00','2026-12-24'),
            ('2026-12-28T16:14:00-05:00','2026-12-24'),
            ('2026-12-28T16:15:00-05:00','2026-12-28'),
            ('2027-01-01T20:00:00-05:00','2026-12-31'),
        ]:
            with self.subTest(stamp=stamp):
                self.assertEqual(risk.latest_closed_us_trading_day(dt.datetime.fromisoformat(stamp)),
                                 dt.date.fromisoformat(expected))

    def setUp(self):
        st.cache_data.clear()

    def tearDown(self):
        st.cache_data.clear()

    def test_dated_json_history_is_idempotent_and_excludes_stale_failures(self):
        day = dt.date(2026,12,4)
        good = risk.ShortRiskResult(ticker='NVDA',date=day,short_risk_score=8,
                                   risk_level='高位反弹衰竭风险',risk_sources=['RSI6大于85'])
        stale = risk.ShortRiskResult(ticker='OLD',date=dt.date(2026,12,3),short_risk_score=9)
        failed = risk.ShortRiskResult(ticker='FAIL',date=day,short_risk_score=9,error='offline')
        with tempfile.TemporaryDirectory() as folder, patch.object(risk,'OUTPUT_DIR',Path(folder)):
            risk.save_signal_details([good,stale,failed],day)
            path=risk.save_signal_details([good,stale,failed],day)
            payload=json.loads(path.read_text(encoding='utf-8'))
        self.assertEqual([r['ticker'] for r in payload['history']],['NVDA'])
        self.assertEqual(payload['history'][0]['risk_sources'],['RSI6大于85'])
        self.assertEqual(len(payload['records']),3)

    def test_monitor_outputs_json_and_text_without_word(self):
        day=dt.date(2026,12,4)
        row=risk.ShortRiskResult(ticker='NVDA',date=day,short_risk_score=8)
        with tempfile.TemporaryDirectory() as folder, patch.object(risk,'OUTPUT_DIR',Path(folder)), \
                patch.object(risk,'TICKERS',['NVDA']), patch.object(risk,'setup_logging'), \
                patch.object(risk,'latest_closed_us_trading_day',return_value=day), \
                patch.object(risk,'analyze_stock',return_value=row), patch.object(risk.time,'sleep'):
            json_path,txt_path,_=risk.run_monitor()
            self.assertEqual(json_path.suffix,'.json')
            self.assertTrue(txt_path.exists())
            self.assertEqual(list(Path(folder).glob('*.docx')),[])

    def test_web_table_joins_exact_signal_day_and_has_only_requested_columns(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict(os.environ,{'REPORT_BASE_DIR':folder}):
            target=Path(folder)/'drop'/'short-risk'
            target.mkdir(parents=True)
            (target/'RISK.txt').write_text('2026-12-03 NVDA(1) 8分\n2026-12-04 NVDA(2) 7分\n',encoding='utf-8')
            (target/'signals.json').write_text(json.dumps({'history':[
                {'ticker':'NVDA','data_date':'2026-12-03','risk_level':'高位反弹衰竭风险','risk_sources':['旧日风险']},
                {'ticker':'NVDA','data_date':'2026-12-04','risk_level':'短线过热，容易回踩','risk_sources':['当日风险']}
            ]}),encoding='utf-8')
            app=AppTest.from_file(str(ROOT/'app.py')).run(timeout=20)
            app.sidebar.radio[0].set_value('短线风险').run(timeout=20)
            self.assertFalse(app.exception)
            frame=app.dataframe[0].value
            self.assertEqual(list(frame.columns),['日期','股票','触发次数','信号/评分','风险等级','主要风险'])
            self.assertEqual(frame['主要风险'].tolist(),['当日风险','旧日风险'])
            self.assertEqual(len(app.expander),0)
            self.assertFalse(any('报告' in m.label for m in app.metric))

    def test_details_appearing_after_first_render_reload_and_normalize_dates(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict(os.environ,{'REPORT_BASE_DIR':folder}):
            target=Path(folder)/'drop'/'short-risk'
            target.mkdir(parents=True)
            (target/'RISK.txt').write_text('2026-12-04 TESTCACHE(1) 8分\n',encoding='utf-8')
            app=AppTest.from_file(str(ROOT/'app.py')).run(timeout=20)
            app.sidebar.radio[0].set_value('短线风险').run(timeout=20)
            self.assertEqual(app.dataframe[0].value['主要风险'].iloc[0],'历史明细未记录')
            (target/'signals.json').write_text(json.dumps({'history':[
                {'ticker':' testcache ','data_date':'2026-12-04T00:00:00',
                 'risk_level':'高位反弹衰竭风险','risk_sources':['已同步的风险明细']}
            ]}),encoding='utf-8-sig')
            app.run(timeout=20)
            self.assertFalse(app.exception)
            self.assertEqual(app.dataframe[0].value['主要风险'].iloc[0],'已同步的风险明细')
            self.assertEqual(app.dataframe[0].value['风险等级'].iloc[0],'高位反弹衰竭风险')
