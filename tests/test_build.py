from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from scripts import build

SKILL = Path(__file__).resolve().parents[1]
PYTHON = sys.executable


def preview_data(deck: Path) -> dict:
    content = (deck / "review.html").read_text(encoding="utf-8")
    match = re.search(r'<script type="application/json" id="project">(.*?)</script>', content, re.S)
    assert match is not None
    return json.loads(match[1])


class BuildTests(unittest.TestCase):
    def setUp(self) -> None:
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.deck = Path(scratch.name)
        (self.deck / "web").mkdir()
        (self.deck / "dist").mkdir()
        (self.deck / "yf-deck.json").write_text(
            '{"title":"测试稿","slides":[{"title":"示例"}]}', encoding="utf-8"
        )

    def command(self, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [PYTHON, "-X", "utf8", str(SKILL / "scripts/build.py"), args[0], str(self.deck), *args[1:]],
            capture_output=True, encoding="utf-8", check=True,
        )

    def test_previous_artifacts_are_not_advertised_as_current(self) -> None:
        entry = self.deck / "web/index.html"
        entry.write_text("<!doctype html><html lang='zh-CN'><head></head><body>初版</body></html>", encoding="utf-8")
        original_pptx = self.deck / "dist/deck.pptx"
        original_pptx.write_bytes(b"previous-export")
        self.command("export", "--html-only")
        self.assertEqual(preview_data(self.deck)["html"], "dist/deck.html")
        self.assertEqual(list((self.deck / "dist").glob("yf-export-*")), [])

        entry.write_text(entry.read_text(encoding="utf-8").replace("初版", "修改版"), encoding="utf-8")
        self.command("preview")
        model = preview_data(self.deck)
        self.assertFalse(model["html"], "改稿后仍显示旧 HTML 下载")
        self.assertFalse(model["pptx"], "改稿后仍显示旧 PPTX 下载")
        self.assertTrue(model["exportNotice"])
        self.assertIn("初版", (self.deck / "dist/deck.html").read_text(encoding="utf-8"))
        self.assertEqual(original_pptx.read_bytes(), b"previous-export")

    def test_four_by_three_compiles_to_matching_preview(self) -> None:
        (self.deck / "yf-deck.json").write_text(
            '{"title":"课堂展示","ratio":"4:3","slides":[{"title":"示例"}]}', encoding="utf-8"
        )
        parts = self.deck / "web/slides"
        parts.mkdir()
        (self.deck / "web/theme.json").write_text('{"title":"课堂展示"}', encoding="utf-8")
        (parts / "s01.html").write_text('<main><h1>一页示例</h1></main>', encoding="utf-8")
        result = self.command("export", "--html-only")
        self.assertIn("deck_shell", result.stdout)
        self.assertIn('data-canvas="1440x1080"', (self.deck / "dist/deck.html").read_text(encoding="utf-8"))
        self.assertEqual(preview_data(self.deck)["ratio"], "1440x1080")

    def test_notes_update_invalidates_pptx_only(self) -> None:
        entry = self.deck / "web/index.html"
        entry.write_text("<!doctype html><html><head></head><body>示例</body></html>", encoding="utf-8")
        self.command("export", "--html-only")
        meta_path = self.deck / "yf-deck.json"
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        output = self.deck / "dist/deck.pptx"
        output.write_bytes(b"exported-pptx")
        output.with_suffix(".yf.json").write_text(json.dumps({
            "input": build.pptx_input_digest((self.deck / "dist/deck.html").read_bytes(), meta),
            "output": hashlib.sha256(output.read_bytes()).hexdigest(),
        }), encoding="utf-8")
        self.command("preview")
        self.assertEqual(preview_data(self.deck)["pptx"], "dist/deck.pptx")

        meta["slides"][0]["notes"] = "更新讲者备注"
        meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        self.command("preview")
        self.assertFalse(preview_data(self.deck)["pptx"])
        self.assertEqual(preview_data(self.deck)["html"], "dist/deck.html")
        self.assertEqual(output.read_bytes(), b"exported-pptx")

    def test_portrait_chart_uses_exported_canvas_when_not_declared(self) -> None:
        try:
            from pptx import Presentation
            from pptx.util import Pt
        except ImportError:
            self.skipTest("需要 python-pptx 才能核验原生图表")

        path = self.deck / "dist/deck.pptx"
        pptx = Presentation()
        pptx.slide_width, pptx.slide_height = Pt(540), Pt(720)
        pptx.slides.add_slide(pptx.slide_layouts[6])
        pptx.save(path)
        spec = {
            "ratio": "3:4",
            "slides": [{"title": "数据", "charts": [{
                "id": "data", "box": [80, 1020, 900, 300], "categories": ["甲", "乙"],
                "series": [{"name": "观测值", "values": [2, 5]}],
            }]}],
        }
        build.add_editable_details(path, spec)
        chart = next(shape for shape in Presentation(path).slides[0].shapes if shape.has_chart)
        self.assertEqual(chart.left, Pt(40))
        self.assertEqual(chart.top, Pt(510))
        self.assertEqual(tuple(chart.chart.series[0].values), (2, 5))

    def test_doctor_explains_dependency_free_html_and_missing_pptx_tools(self) -> None:
        doctor = SKILL / "scripts/doctor.py"
        runs = []
        for extra in ([], ["--html-only"]):
            runs.append(subprocess.run(
                [PYTHON, "-S", "-X", "utf8", str(doctor), "--json", *extra], capture_output=True, encoding="utf-8",
            ))
        pptx_run, web_run = runs
        self.assertEqual(pptx_run.returncode, 1, pptx_run.stderr)
        self.assertEqual(web_run.returncode, 0, web_run.stderr)
        status = json.loads(web_run.stdout)
        self.assertTrue(status["html_export"])
        self.assertFalse(status["pptx_export"])
        self.assertIn("python-pptx", status["missing_packages"])

    def test_review_links_to_export_without_embedding_a_second_copy(self):
        entry = self.deck / "web/index.html"
        entry.write_text("<!doctype html><html><head></head><body>内容</body></html>", encoding="utf-8")
        self.command("export", "--html-only")
        data = preview_data(self.deck)
        self.assertEqual(data["html"], "dist/deck.html")
        self.assertNotIn("htmlDownload", data)

    def test_enabled_wheel_moves_once_per_gesture_and_ignores_zoom(self):
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("滚轮测试需要 Playwright。")
        from _runtime_utils import launch_chromium

        parts = self.deck / "web/slides"
        parts.mkdir()
        for i in range(1, 4):
            (parts / f"s{i:02}.html").write_text(f"<main><h1>第 {i} 页</h1></main>", encoding="utf-8")
        (self.deck / "web/theme.json").write_text('{"wheel_navigation":true}', encoding="utf-8")
        self.command("export", "--html-only")
        with sync_playwright() as playwright:
            try:
                browser = launch_chromium(playwright)
            except RuntimeError as error:
                self.skipTest(str(error))
            with browser:
                page = browser.new_page(offline=True)
                page.goto((self.deck / "dist/deck.html").as_uri())
                wheel = """settings => window.dispatchEvent(new WheelEvent('wheel', settings))"""
                current = "() => window.deckApi.current()"
                page.evaluate(wheel, {"deltaY": 100, "ctrlKey": True})
                self.assertEqual(page.evaluate(current), 1)
                page.evaluate(wheel, {"deltaX": 120, "deltaY": 10})
                self.assertEqual(page.evaluate(current), 1)
                page.evaluate(wheel, {"deltaY": 100})
                page.evaluate(wheel, {"deltaY": 100})
                self.assertEqual(page.evaluate(current), 2)
                page.keyboard.press("ArrowDown")
                self.assertEqual(page.evaluate(current), 3)


if __name__ == "__main__":
    unittest.main()
