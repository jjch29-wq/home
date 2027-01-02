"""Run selected Central and Sinincheon tests using only unittest as the runner."""
from pathlib import Path
import sys
import unittest


TESTS = (
    'test_central_daily_services',
    'test_daily_history_query',
    'test_sinincheon_save',
    'test_sinincheon_refresh',
    'test_central_storage_safety',
    'test_central_multi_site_profiles',
    'test_central_daily_record_save',
    'test_central_inspection_batch',
    'test_central_daily_date_context',
    'test_central_daily_input_summary',
    'test_central_table_search',
    'test_sinincheon_shortcuts',
    'test_sinincheon_history',
    'test_executive',
    'test_site_isolation',
)


def main():
    tests = Path(__file__).resolve().parent
    sys.path[:0] = [str(tests), str(tests.parent / 'src')]
    (tests.parents[1] / 'tmp').mkdir(exist_ok=True)
    suite = unittest.defaultTestLoader.loadTestsFromNames(TESTS)
    result = unittest.TextTestRunner(verbosity=2 if '-v' in sys.argv else 1).run(suite)
    return 0 if result.wasSuccessful() and not result.skipped else 1


if __name__ == '__main__':
    sys.exit(main())
