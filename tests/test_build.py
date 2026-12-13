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
from tests._inproc import call_main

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

    def command(self, *args: str, subproc: bool = False):
        argv = [args[0], str(self.deck), *args[1:]]
        if subproc:
            return subprocess.run(
                [PYTHON, "-X", "utf8", str(SKILL / "scripts/build.py"), *argv],
                capture_output=True, encoding="utf-8", check=True,
            )
        proc = call_main(build.main, argv)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return proc

    def test_native_table_writes_lines_before_cell_fill(self) -> None:
        from html_to_pptx import _emit_table_item
        from pptx import Presentation
        from pptx.oxml.ns import qn

        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        cell = {"text": "数据", "backgroundColor": "#E5F2DF", "bgAlpha": 1,
                "borders": {"bottom": [2, "#394C41", "solid"]}}
        item = {"rect": {"x": 20, "y": 50, "w": 620, "h": 260}, "nRows": 2, "nCols": 2,
                "rows": [{"cells": [cell, {"text": "示例"}]}] * 2}
        table = _emit_table_item(slide, item).table
        for index, fill in enumerate(("a:solidFill", "a:noFill")):
            props = table.cell(0, index)._tc.get_or_add_tcPr()
            self.assertEqual([node.tag for node in props],
                             [qn(name) for name in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", fill)])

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
        # 保留 1 个完整端到端 CLI subprocess 黑盒冒烟
        result = self.command("export", "--html-only", subproc=True)
        self.assertIn("deck_shell", result.stdout)
        content = (self.deck / "dist/deck.html").read_text(encoding="utf-8")
        self.assertIn('data-canvas="1440x1080"', content)
        self.assertNotIn("yf-glass-lens", content)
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
        self.assertIn("python-pptx", json.loads(pptx_run.stdout)["missing_packages"])
        self.assertEqual(status["missing_packages"], [])
        self.assertEqual(status["skipped"], ["pptx", "chromium", "renderer"])

    def test_review_links_to_export_without_embedding_a_second_copy(self):
        entry = self.deck / "web/index.html"
        entry.write_text("<!doctype html><html><head></head><body>内容</body></html>", encoding="utf-8")
        self.command("export", "--html-only")
        data = preview_data(self.deck)
        self.assertEqual(data["html"], "dist/deck.html")
        self.assertNotIn("htmlDownload", data)


class BuildBrowserTests(unittest.TestCase):
    """共享单次 Chromium 启动，按用例创建独立 browser context（100% 隔离且省 1 次浏览器冷启）。"""

    _pw = None
    _browser = None

    @classmethod
    def setUpClass(cls) -> None:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            raise unittest.SkipTest("浏览器测试需要 Playwright。")
        from _runtime_utils import launch_chromium

        cls._pw = sync_playwright().start()
        try:
            cls._browser = launch_chromium(
                cls._pw, args=["--use-angle=swiftshader", "--enable-unsafe-swiftshader"]
            )
        except RuntimeError as error:
            cls._pw.stop()
            cls._pw = None
            raise unittest.SkipTest(str(error))

    @classmethod
    def tearDownClass(cls) -> None:
        if cls._browser is not None:
            cls._browser.close()
            cls._browser = None
        if cls._pw is not None:
            cls._pw.stop()
            cls._pw = None

    def setUp(self) -> None:
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.deck = Path(scratch.name)
        (self.deck / "web").mkdir()
        (self.deck / "dist").mkdir()
        (self.deck / "yf-deck.json").write_text(
            '{"title":"测试稿","slides":[{"title":"示例"}]}', encoding="utf-8"
        )

    def _export_html(self) -> None:
        proc = call_main(build.main, ["export", str(self.deck), "--html-only"])
        self.assertEqual(proc.returncode, 0, proc.stderr)

    def test_offline_chart_and_invalid_revision(self):
        parts = self.deck / "web/slides"
        parts.mkdir()
        chart = dict(id="seats", type="line", box=[100, 250, 1500, 590],
                     categories=["晚八点", "晚九点"], series=[dict(name="东厅", values=[52, 24])])
        meta = dict(title="夜读", slides=[dict(title="清点", charts=[chart])])
        (self.deck/"yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        source = ('<div data-yf-native-chart="seats" style="position:absolute;left:100px;top:250px;'
                  'width:1500px;height:590px"></div><div data-yf-value="seats:0:0-1">净减 {value} 人</div>')
        part = parts/"s01.html"
        part.write_text(source, encoding="utf-8")
        self._export_html()
        result = self.deck/"dist/deck.html"
        known = result.read_bytes()
        ctx = self._browser.new_context(offline=True)
        self.addCleanup(ctx.close)
        page = ctx.new_page()
        page.goto(result.as_uri())
        self.assertEqual(page.locator('table[data-yf-fallback] td').all_text_contents(), ["52", "24"])
        self.assertTrue(page.get_by_text("净减 28 人").is_visible())
        self.assertEqual(part.read_text(encoding="utf-8"), source)
        part.write_text("<p>漏掉了整张图</p>", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "缺少图框"):
            call_main(build.main, ["export", str(self.deck), "--html-only"])
        self.assertEqual(result.read_bytes(), known)

    def test_frame_dissolve_respects_custom_duration_and_reduced_motion(self):
        parts = self.deck / "web/slides"
        parts.mkdir()
        for i, color in enumerate(("red", "green", "blue"), 1):
            src = f'<svg xmlns="http://www.w3.org/2000/svg" width="100" height="50"><rect width="100" height="50" fill="{color}"/></svg>'
            (self.deck / f"web/{i}.svg").write_text(src, encoding="utf-8")
            meta = {"slide_number": i, "transition": "morph"}
            if i == 3:
                meta["transition_dur"] = 1380
            (parts / f"s{i:02}.html").write_text(
                f'<!-- slide: {json.dumps(meta)} -->\n<img data-morph-id="view" src="{i}.svg" '
                f'style="position:absolute;left:{100 if i == 1 else 750}px;top:200px;width:640px;height:320px">',
                encoding="utf-8")
        (self.deck / "web/theme.json").write_text('{"motion":"refined"}', encoding="utf-8")
        self._export_html()
        ctx = self._browser.new_context(offline=True, reduced_motion="no-preference")
        self.addCleanup(ctx.close)
        page = ctx.new_page()
        page.goto((self.deck / "dist/deck.html").as_uri())
        read = """() => {
          const anim = document.querySelector('.is-active img').getAnimations()[0];
          return [anim.effect.getTiming().duration, +anim.effect.getKeyframes()[0].opacity];
        }"""
        page.keyboard.press("ArrowRight")
        duration, opacity = page.evaluate(read)
        self.assertGreater(duration, 1100)
        self.assertEqual(opacity, 0)
        page.keyboard.press("ArrowRight")
        self.assertEqual(page.evaluate(read)[0], 1380)
        page.emulate_media(reduced_motion="reduce")
        page.keyboard.press("ArrowLeft")
        self.assertEqual(page.locator(".deck-morph-underlay").count(), 0)
        self.assertEqual(page.evaluate("window.deckApi.current()"), 2)

    def test_enabled_wheel_moves_once_per_gesture_and_ignores_zoom(self):
        parts = self.deck / "web/slides"
        parts.mkdir()
        for i in range(1, 4):
            (parts / f"s{i:02}.html").write_text(f"<main><h1>第 {i} 页</h1></main>", encoding="utf-8")
        (self.deck / "web/theme.json").write_text('{"wheel_navigation":true}', encoding="utf-8")
        self._export_html()
        ctx = self._browser.new_context(offline=True)
        self.addCleanup(ctx.close)
        page = ctx.new_page()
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

    def test_liquid_glass_refracts_local_photo_offline_and_falls_back(self):
        try:
            from PIL import Image, ImageDraw
        except ImportError:
            self.skipTest("液态玻璃测试需要 Pillow。")

        parts = self.deck / "web/slides"
        parts.mkdir()
        photo = Image.new("RGB", (480, 270), (230, 20, 20))
        ImageDraw.Draw(photo).rectangle((288, 0, 480, 270), fill=(20, 20, 230))
        photo.save(self.deck / "web/photo.png")
        (self.deck / "yf-deck.json").write_text(
            '{"title":"材质测试","slides":[{"title":"首页"},{"title":"玻璃"}]}', encoding="utf-8"
        )
        (parts / "s01.html").write_text("<h1>首页</h1>", encoding="utf-8")
        (parts / "s02.html").write_text(
            '<img data-yf-glass-backdrop src="photo.png" alt="">'
            '<section id="glass" data-yf-glass="clear" '
            'style="position:absolute;left:600px;top:300px;width:570px;height:360px">'
            '<h2>可编辑标题</h2></section><aside data-yf-glass="tinted">摘要</aside>',
            encoding="utf-8",
        )
        self._export_html()
        url = (self.deck / "dist/deck.html").as_uri()
        ctx = self._browser.new_context(offline=True)
        self.addCleanup(ctx.close)
        page = ctx.new_page()
        page.goto(url)
        self.assertEqual(page.locator(".yf-glass-lens").count(), 0)
        page.keyboard.press("ArrowRight")
        lens = page.locator("#glass > canvas.yf-glass-lens")
        lens.wait_for(state="visible", timeout=5000)
        red, _, blue, alpha = lens.evaluate(
            "el => Array.from(el.getContext('2d').getImageData(el.width - 3, el.height / 2, 1, 1).data)"
        )
        self.assertGreater(alpha, 200)
        self.assertGreater(red, blue, "右侧玻璃边缘应向内取到红色区域")
        self.assertTrue(page.get_by_role("heading", name="可编辑标题").is_visible())
        self.assertEqual(page.locator('[data-yf-glass="tinted"] canvas').count(), 0)

        reduced_ctx = self._browser.new_context(offline=True, reduced_motion="reduce")
        self.addCleanup(reduced_ctx.close)
        reduced = reduced_ctx.new_page()
        reduced.goto(f"{url}?slide=2")
        self.assertEqual(reduced.locator(".yf-glass-lens").count(), 0)
        self.assertEqual(reduced.locator("#glass").evaluate("el => getComputedStyle(el).backdropFilter"), "none")
        self.assertTrue(reduced.get_by_role("heading", name="可编辑标题").is_visible())


if __name__ == "__main__":
    unittest.main()
