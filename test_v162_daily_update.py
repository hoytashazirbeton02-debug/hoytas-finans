"""Use only disposable profiles; test the clock and persistent daily gate."""
from datetime import datetime
from tempfile import TemporaryDirectory
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import unittest
from hybrid_auto_update import claim_daily_update, next_daily_update_delay_ms

class DailyUpdateTest(unittest.TestCase):
    def test_morning_and_restart(self):
        with TemporaryDirectory() as d:
            self.assertFalse(claim_daily_update(d, datetime(2026,12,23,7,59)))
            self.assertEqual(next_daily_update_delay_ms(d,datetime(2026,12,23,7,59)),60000)
            self.assertTrue(claim_daily_update(d, datetime(2026,12,23,8)))
            self.assertFalse(claim_daily_update(d, datetime(2026,12,23,18)))
            self.assertEqual(next_daily_update_delay_ms(d,datetime(2026,12,24,7,59)),60000)
            self.assertTrue(claim_daily_update(d, datetime(2026,12,24,12)))
            self.assertFalse(claim_daily_update(d, datetime(2026,12,24,12,1)))
    def test_multiple_instances(self):
        with TemporaryDirectory() as d, ThreadPoolExecutor(max_workers=8) as pool:
            results=list(pool.map(lambda _:claim_daily_update(d,datetime(2026,12,23,9)),range(16)))
            self.assertEqual(sum(results),1)
    def test_gate_is_wired_and_sync_unchanged(self):
        source=Path(__file__).with_name("hoytas.py").read_text(encoding="utf-8")
        self.assertIn("due = claim_daily_update(USER_DATA_DIR)",source)
        self.assertIn("self._schedule_daily_update()",source)
        self.assertNotIn("self.after(15*60*1000, self.check_for_updates_silent)",source)
        self.assertIn("self.install_update_package(package=str(path), source=\"auto\")",source)

if __name__ == "__main__":
    unittest.main()
