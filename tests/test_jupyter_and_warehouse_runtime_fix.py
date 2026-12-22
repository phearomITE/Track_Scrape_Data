import json
import unittest
from pathlib import Path


class JupyterAndWarehouseRuntimeFixTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.root = Path(__file__).resolve().parents[1]

    def test_sql_migrations_strip_windows_utf8_bom(self):
        source = (self.root / "warehouse/etl/run.py").read_text(encoding="utf-8")
        self.assertIn('read_text(encoding="utf-8-sig")', source)

    def test_banner_notebook_uses_partial_day_safe_export(self):
        notebook = json.loads(
            (self.root / "Banner_Tracking_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        source = "\n".join(str(cell.get("source", "")) for cell in notebook["cells"])
        self.assertIn("ALLOW_PARTIAL_EXPORT = True", source)
        self.assertIn("PARTIAL-DAY SAFE MODE", source)
        self.assertNotIn("Execution-group Banner coverage is incomplete", source)

    def test_banner_notebook_code_cells_compile(self):
        notebook = json.loads(
            (self.root / "Banner_Tracking_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        for index, cell in enumerate(notebook["cells"]):
            if cell.get("cell_type") != "code":
                continue
            source = str(cell.get("source", ""))
            if source.lstrip().startswith("%"):
                continue
            compile(source, f"Banner_Tracking_Jupyter.ipynb cell {index}", "exec",
                    flags=0x2000)

    def test_single_day_run_recovers_missing_month_days_before_export(self):
        notebook = json.loads(
            (self.root / "Banner_Tracking_Jupyter.ipynb").read_text(encoding="utf-8")
        )
        source = "\n".join(str(cell.get("source", "")) for cell in notebook["cells"])
        self.assertIn("AUTO_RECOVER_MISSING_MONTH_DAYS = True", source)
        self.assertIn("missing_month_ranges_to_recover", source)
        self.assertIn(
            "db.missing_track_ranges('BANNER', export_execution_from, EXPORT_TO)",
            source,
        )
        self.assertIn("export_excel(db, banner_template, output, EXPORT_FROM, EXPORT_TO)", source)


if __name__ == "__main__":
    unittest.main()
