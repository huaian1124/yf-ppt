"""yf-PPT v4.1.0 回归测试：封面风格盲选台、CleanShot X 式截图装裱脱敏、浏览器 E 键直改与舞台控场。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (REPO, SCRIPTS, ENGINE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import build
import deck_shell
import frame_screenshot
import html_to_pptx
import review_notes
import style_preview
from tests._inproc import call_main


class V410StylePreviewFramingStageTests(unittest.TestCase):
    def test_style_preview_stdlib_python_S_xss_and_playwright_select(self) -> None:
        """style_preview 兼容 python -S、防 XSS 转义、支持 build.py style-preview 与浏览器点选交互。"""
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import style_preview, frame_screenshot; "
            "h = style_preview.render_style_preview_html('测试<script>alert(1)</script>标题', '副题', ['要点一', '要点二']); "
            "g = frame_screenshot.compute_frame_geometry(1600, 1000, 1920, 1080, padding='standard'); "
            "print(len(style_preview.STYLE_PRESETS), '<script>alert(1)' not in h, g['img_w'] > 0)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("4 True True", proc.stdout)

        from playwright.sync_api import sync_playwright

        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            res = call_main(
                build.main,
                [
                    "style-preview",
                    str(d),
                    "--title",
                    "2026 智能产线架构跃迁",
                    "--subtitle",
                    "季度研发架构评审会",
                    "--points",
                    "多母版直注|真像素对比度|纯 Morph 运镜",
                ],
            )
            self.assertEqual(res.returncode, 0, res.stderr)
            preview_html = d / "style-preview.html"
            self.assertTrue(preview_html.is_file())

            with sync_playwright() as p:
                browser = html_to_pptx._launch_chromium(p)
                try:
                    page = browser.new_page(viewport={"width": 1440, "height": 900})
                    page.goto(preview_html.as_uri(), wait_until="load")
                    styles = page.evaluate("window.stylePreviewApi.listStyles()")
                    self.assertEqual(len(styles), 4)
                    # 按数字键 4 切换至 swiss-grid 风格
                    page.keyboard.press("4")
                    choice = page.evaluate("window.stylePreviewApi.getChoice()")
                    self.assertEqual(choice["schema"], "yf-style-choice/v1")
                    self.assertEqual(choice["style_id"], "swiss-grid")
                finally:
                    browser.close()

    def test_frame_screenshot_contain_geometry_backdrops_and_redaction(self) -> None:
        """CleanShot X 式程序化装裱不裁切内容，支持 5 种托底风格、窗口顶栏与局部高斯模糊脱敏。"""
        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            src = d / "raw-dashboard.png"
            # 构造高频黑白棋盘格图以精确验证脱敏区域模糊生效、非脱敏区仍保持锐利
            im = Image.new("RGB", (800, 500), (245, 245, 245))
            draw = ImageDraw.Draw(im)
            for y in range(0, 500, 10):
                for x in range(0, 800, 10):
                    if (x // 10 + y // 10) % 2 == 0:
                        draw.rectangle([x, y, x + 9, y + 9], fill=(20, 30, 45))
            im.save(src)

            out_swiss = d / "framed-swiss.png"
            meta = frame_screenshot.frame_screenshot(
                src,
                out_swiss,
                ratio="16:10",
                backdrop="swiss-grid",
                padding="standard",
                alignment="center",
                corners="small",
                shadow="editorial",
                redact_boxes=[[10.0, 10.0, 30.0, 20.0]],
                browser_bar=True,
            )
            self.assertTrue(meta["ok"])
            self.assertEqual(tuple(meta["size"]), (1920, 1200))
            self.assertEqual(meta["redacted_count"], 1)
            framed = Image.open(out_swiss).convert("RGB")
            self.assertEqual(framed.size, (1920, 1200))

            # 校验原图等比缩放未拉伸变形
            geo = meta["geometry"]
            self.assertAlmostEqual(geo["img_w"] / geo["img_h"], 800 / 500, delta=0.03)

            # 校验脱敏区（左上棋盘格）方差显著低于未脱敏区（右下棋盘格）
            def _region_std(crop: Image.Image) -> float:
                gray = crop.convert("L")
                vals = list(gray.get_flattened_data() if hasattr(gray, "get_flattened_data") else gray.getdata())
                mean = sum(vals) / len(vals)
                return (sum((v - mean) ** 2 for v in vals) / len(vals)) ** 0.5

            ix, iy, iw, ih = geo["img_x"], geo["img_y"], geo["img_w"], geo["img_h"]
            red_crop = framed.crop((int(ix + iw * 0.14), int(iy + ih * 0.13), int(ix + iw * 0.36), int(iy + ih * 0.27)))
            sharp_crop = framed.crop((int(ix + iw * 0.60), int(iy + ih * 0.60), int(ix + iw * 0.85), int(iy + ih * 0.85)))
            self.assertLess(_region_std(red_crop), _region_std(sharp_crop) * 0.45)

    def test_deck_shell_v410_edit_overview_blank_laser_and_slide_id_e2e(self) -> None:
        """实测 deck.html data-slide-id 绑定、E 键直改导出 text-edits.json、Esc 宫格、B/W 黑白屏与 L 激光笔。"""
        from playwright.sync_api import sync_playwright

        html_doc = deck_shell.assemble_deck_html(
            slides=[
                {"slide_id": "intro-cover", "html": "<h1 style='padding:120px;font-size:64px'>原始封面标题</h1>", "bg": "#12151C"},
                {"slide_id": "core-data", "html": "<h2 style='padding:120px;font-size:56px'>第二页核心数据</h2>", "bg": "#F6F7F9"},
                {"slide_id": "final-act", "html": "<h2 style='padding:120px;font-size:56px'>第三页落地行动</h2>", "bg": "#12151C"},
            ],
            title="v4.1 舞台控场与直改实测",
            theme={"motion": "refined"},
        )
        with tempfile.TemporaryDirectory() as td:
            out_html = Path(td) / "deck.html"
            out_html.write_text(html_doc, encoding="utf-8")
            with sync_playwright() as p:
                browser = html_to_pptx._launch_chromium(p)
                try:
                    page = browser.new_page(viewport={"width": 1280, "height": 720})
                    page.goto(out_html.as_uri(), wait_until="load")
                    self.assertEqual(page.evaluate("window.deckApi.currentSlideId()"), "intro-cover")

                    # 1. E 键开启直改模式，修改标题并导出 yf-text-edits/v1
                    page.keyboard.press("e")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-edit-open')"))
                    h1 = page.locator("section[data-slide-id='intro-cover'] h1")
                    h1.evaluate("el => { el.textContent = '修订后封面标题'; el.dispatchEvent(new Event('input', { bubbles: true })); }")
                    edits = page.evaluate("window.deckApi.getTextEdits()")
                    self.assertEqual(edits["schema"], "yf-text-edits/v1")
                    self.assertEqual(edits["target_slides"], [1])
                    self.assertEqual(edits["edits"][0]["slide_id"], "intro-cover")
                    self.assertEqual(edits["edits"][0]["original"], "原始封面标题")
                    self.assertEqual(edits["edits"][0]["updated"], "修订后封面标题")

                    # 校验 review_notes.py 原生兼容 yf-text-edits/v1 载荷
                    parsed = review_notes.parse_review_notes_payload(edits, total_slides=3)
                    self.assertEqual(parsed["only_slides_arg"], "1")
                    self.assertIn("修订后封面标题", parsed["notes"][0]["comment"])

                    # 2. 按 Esc 先退出直改模式，再按 Esc 打开宫格总览并点击第 3 页跳转
                    page.keyboard.press("Escape")
                    self.assertFalse(page.evaluate("document.body.classList.contains('yf-edit-open')"))
                    page.keyboard.press("Escape")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-overview-open')"))
                    page.locator(".yf-overview-card").nth(2).click()
                    self.assertFalse(page.evaluate("document.body.classList.contains('yf-overview-open')"))
                    self.assertEqual(page.evaluate("window.deckApi.currentSlideId()"), "final-act")

                    # 3. B/W 观众屏黑白屏 + Esc 恢复
                    page.keyboard.press("b")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-blank-black')"))
                    page.keyboard.press("w")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-blank-white')"))
                    self.assertFalse(page.evaluate("document.body.classList.contains('yf-blank-black')"))
                    page.keyboard.press("Escape")
                    self.assertFalse(page.evaluate("document.body.classList.contains('yf-blank-white')"))

                    # 4. L 键激光笔跟随指针
                    page.keyboard.press("l")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-laser-open')"))
                    page.mouse.move(420, 260)
                    pos = page.evaluate("(() => { const d = document.getElementById('yf-laser-dot'); return [d.style.left, d.style.top]; })()")
                    self.assertEqual(pos, ["420px", "260px"])
                finally:
                    browser.close()


if __name__ == "__main__":
    unittest.main()
