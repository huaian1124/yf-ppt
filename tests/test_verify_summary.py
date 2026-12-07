import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from PIL import Image


SKILL = Path(__file__).resolve().parents[1]


class VerifySummaryTests(unittest.TestCase):
    def test_summary_points_to_full_report_and_local_evidence(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            web = root / "web"
            web.mkdir()
            entry = web / "index.html"
            entry.write_text("""<!doctype html><html><head><style>
            html,body{margin:0;background:#fff;}
            .slide{position:relative;width:640px;height:360px;background:#fff}
            h1{position:absolute;left:55px;top:40px;color:#e8e8e8;font:42px sans-serif}
            </style></head><body data-canvas="640x360"><main data-stage>
            <section class="slide is-active" data-slide="1"><h1>浅色标题 Contrast</h1>
            </section></main></body></html>""", encoding="utf-8")
            verify = root / "verify"
            invocation = [sys.executable, "-X", "utf8", str(SKILL / "engine/scripts/verify_deck.py"),
                          "--html", str(entry), "--out-dir", str(verify), "--skip-pptx",
                          "--summary", "--crops"]
            result = subprocess.run(invocation, capture_output=True, encoding="utf-8", timeout=50)
            self.assertEqual(result.returncode, 1, result.stderr or result.stdout)
            summary = json.loads(result.stdout)
            details = json.loads(Path(summary["report"]).read_text(encoding="utf-8"))
            self.assertFalse(summary["verification_ok"])
            self.assertEqual(summary["issue_count"], len(details["issue_details"]))
            issue = next(item for item in summary["issues"] if item["code"] == "low-contrast-text")
            self.assertEqual(issue["page"], 1)
            self.assertTrue(issue["fix_ref"].endswith("#low-contrast-text"))
            with Image.open(issue["crop"]) as crop:
                self.assertLessEqual(max(crop.size), 512)
                self.assertLess(crop.height, 360)


if __name__ == "__main__":
    unittest.main()
