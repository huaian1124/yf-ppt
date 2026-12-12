from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from scripts import setup_runtime


class SetupRuntimeTests(unittest.TestCase):
    def test_modes_only_prepare_the_components_the_workflow_uses(self) -> None:
        for mode, browser, templates in (("inspect", False, False), ("morph", False, False),
                                         ("cinematic", False, False),
                                         ("build", True, False), (None, True, True)):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as folder:
                args = ["setup_runtime.py", folder] + (["--mode", mode] if mode else [])
                with (patch.object(sys, "argv", args), patch.object(setup_runtime.venv, "create"),
                      patch.object(setup_runtime.subprocess, "run") as run,
                      patch.object(setup_runtime, "ensure_template_engine", return_value=Path(folder)) as engine,
                      redirect_stdout(StringIO())):
                    self.assertEqual(setup_runtime.main(), 0)

                commands = [call.args[0] for call in run.call_args_list]
                self.assertIn("python-pptx>=1.0,<2", commands[0])
                self.assertEqual(len(commands), 1 + browser + templates)
                self.assertEqual(any("playwright" in cmd and "chromium" in cmd for cmd in commands), browser)
                self.assertEqual(engine.call_count, int(templates))
                inspect = ["python-pptx>=1.0,<2", "Pillow>=13,<14; python_version >= '3.11'",
                           "Pillow>=10,<13; python_version < '3.11'"]
                self.assertEqual(commands[0][5:8], inspect)
                if mode == "inspect":
                    self.assertEqual(commands[0][5:], inspect)
                if mode == "morph":
                    self.assertEqual(commands[0][5:], inspect + ["numpy>=1.26,<3"])
                if mode == "cinematic":
                    self.assertIn("PyMuPDF>=1.24.4,<2", commands[0])
                    self.assertIn("opencv-python-headless>=4.8,<5", commands[0])
                if browser:
                    self.assertIn("XlsxWriter>=3,<4", commands[0])


    def test_repeated_setup_reuses_success_and_refreshes_after_dependency_removal(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / ".yf-ppt-runtime"
            binary = path / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
            binary.parent.mkdir(parents=True)
            binary.touch()
            metadata = path / ("Lib/site-packages/fixture-1.dist-info" if sys.platform == "win32"
                               else "lib/python3.12/site-packages/fixture-1.dist-info")
            metadata.mkdir(parents=True)
            (metadata / "METADATA").write_text("Name: Fixture", encoding="utf-8")
            args = ["setup_runtime.py", folder, "--mode", "inspect"]
            with (patch.object(sys, "argv", args), patch.object(setup_runtime.subprocess, "run") as run,
                  redirect_stdout(StringIO())):
                self.assertEqual(setup_runtime.main(), 0)
                self.assertEqual(setup_runtime.main(), 0)
                self.assertEqual(run.call_count, 1)
                (metadata / "METADATA").unlink()
                self.assertEqual(setup_runtime.main(), 0)
                self.assertEqual(run.call_count, 2)
                args.append("--refresh")
                self.assertEqual(setup_runtime.main(), 0)
                self.assertEqual(run.call_count, 3)


if __name__ == "__main__":
    unittest.main()
