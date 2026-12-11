import datetime as dt
import unittest
import importlib.util
import json
from pathlib import Path
import tempfile
from unittest.mock import patch
from history_retention import history_cutoff, keep_history, trim_payload


class HistoryRetentionTests(unittest.TestCase):
    def test_calendar_year_boundary_uses_beijing_time(self):
        self.assertEqual(history_cutoff(dt.date(2026,12,31)), '2023-01-01')
        self.assertEqual(history_cutoff(dt.date(2027,1,1)), '2024-01-01')
        self.assertEqual(history_cutoff(dt.datetime(2026,12,31,16,tzinfo=dt.timezone.utc)), '2024-01-01')

    def test_cutoff_inclusive_and_current_records_not_changed(self):
        rows = [{'data_date':d} for d in ['2022-12-31','2023-01-01','2023-12-31','2024-01-01']]
        original = {'history':rows,'records':[{'history_start':'2016-01-01'}],
                    'triggers':[{'data_date':'2026-12-10'}]}
        result = trim_payload(original, dt.date(2026,12,11))
        self.assertEqual(result['history'], rows[1:])
        self.assertEqual(original['history'], rows)
        self.assertEqual(result['records'], original['records'])
        self.assertEqual(result['triggers'], original['triggers'])
        self.assertEqual(keep_history(rows,dt.date(2027,1,1)), rows[-1:])

    def test_cleanup_prunes_all_modules_and_preserves_counts(self):
        spec = importlib.util.spec_from_file_location('cleanup_test',Path(__file__).resolve().parents[1]/'cleanup_old_outputs.py')
        cleanup = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cleanup)
        modules=['super-trend','st-dip','smc','st-pick','smc-pick','drop/short-risk']
        with tempfile.TemporaryDirectory() as folder, patch.object(cleanup,'DATA_DIR',Path(folder)), \
                patch('scripts.history_retention.history_cutoff',return_value='2024-01-01'), \
                patch.object(cleanup,'history_cutoff',return_value='2024-01-01'):
            for module in modules:
                path=Path(folder)/module/'signals.json'
                path.parent.mkdir(parents=True)
                path.write_text(json.dumps({'history':[{'data_date':'2023-12-31'},{'data_date':'2024-01-01'}],
                                            'records':[{'ticker':'TEST'}]}),encoding='utf-8')
            txt=Path(folder)/'drop/short-risk/RISK.txt'
            txt.write_text('2023-12-31 TEST(9) 8分\n2024-01-01 TEST(10) 8分\n',encoding='utf-8-sig')
            cleanup.prune_trigger_history()
            for module in modules:
                payload=json.loads((Path(folder)/module/'signals.json').read_text(encoding='utf-8'))
                self.assertEqual(payload['history'],[{'data_date':'2024-01-01'}])
                self.assertEqual(payload['records'],[{'ticker':'TEST'}])
            self.assertEqual(txt.read_text(encoding='utf-8-sig'),'2024-01-01 TEST(10) 8分\n')
