import unittest
from pathlib import Path


class WindowsLauncherTests(unittest.TestCase):
    def test_launcher_uses_project_python_not_path_python(self):
        root = Path(__file__).resolve().parents[1]
        script = (root / "run_windows.bat").read_text(encoding="utf-8")
        self.assertIn('set "PROJECT_PYTHON=%CD%\\.venv\\Scripts\\python.exe"', script)
        self.assertIn('"%PROJECT_PYTHON%" main.py %*', script)
        self.assertNotIn('\npython main.py %*', script)

    def test_launcher_rejects_non_python_311_environment(self):
        root = Path(__file__).resolve().parents[1]
        script = (root / "run_windows.bat").read_text(encoding="utf-8")
        self.assertIn("sys.version_info[:2] == (3, 11)", script)


if __name__ == "__main__":
    unittest.main()
