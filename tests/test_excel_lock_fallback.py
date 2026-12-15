import tempfile
import unittest
from pathlib import Path

from banner_tracker.exporter import _save_with_excel_lock_fallback


class _LockedOnceWorkbook:
    def __init__(self):
        self.paths = []

    def save(self, path):
        path = Path(path)
        self.paths.append(path)
        if len(self.paths) == 1:
            raise PermissionError("simulated Excel lock")
        path.write_bytes(b"xlsx-test")


class ExcelLockFallbackTests(unittest.TestCase):
    def test_locked_output_uses_refresh_filename_without_crashing(self):
        with tempfile.TemporaryDirectory() as temp:
            requested = Path(temp) / "All Banner Tracking in Sep'26.xlsx"
            workbook = _LockedOnceWorkbook()
            actual = _save_with_excel_lock_fallback(workbook, requested)
            self.assertNotEqual(actual, requested)
            self.assertIn("_REFRESH_", actual.name)
            self.assertTrue(actual.exists())


if __name__ == "__main__":
    unittest.main()
