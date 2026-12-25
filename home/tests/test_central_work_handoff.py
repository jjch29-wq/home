import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.services import work_handoff


class HandoffTests(unittest.TestCase):
    def test_stale_origin_and_multiple_sites(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'Material_Inventory.xlsx'
            path.touch()
            app = SimpleNamespace(db_path=str(path), _inventory_version=(str(path), 'old'),
                                  daily_usage_df=pd.DataFrame(dict(
                                      Date=['2026-12-24','2026-12-23','2026-12-24','2026-12-24'],
                                      Site=['A','B','A','C'])))
            self.assertIn('기록 없음', work_handoff.describe(app))
            with patch.object(work_handoff.platform, 'node', return_value='OFFICE-PC'):
                work_handoff.save_origin(str(path), 'old')
            status = work_handoff.describe(app)
            self.assertIn('2026-12-24 · A / C', status)
            self.assertIn('OFFICE-PC', status)
            self.assertIn('동기화 미확인', status)
            app._inventory_version = (str(path), 'new')
            self.assertNotIn('OFFICE-PC', work_handoff.describe(app))
            app._inventory_load_failed = True
            self.assertNotIn('2026-12-24', work_handoff.describe(app))
