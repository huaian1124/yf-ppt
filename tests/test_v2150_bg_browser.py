"""v2.15.0 浏览器真实按需背景采样对照测试：纯色页零额外渲染 vs 斜纹底纹精准定位细线/图例/说明风险。"""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import verify_deck


def _build_control_html(*, noisy: bool) -> str:
    bg_css = (
        "background-color:#F6F3EC;"
        "background-image:repeating-linear-gradient(-45deg,rgba(25,22,18,0.28) 0 12px,rgba(246,243,236,0.0) 12px 24px);"
        if noisy
        else "background-color:#F6F3EC;"
    )
    seats = "".join(
        '<i class="seat on" style="display:inline-block;width:24px;height:24px;margin:4px;background:#1F3A5F;"></i>'
        if i < 4
        else '<i class="seat" style="display:inline-block;width:24px;height:24px;margin:4px;border:2px solid #8A857C;"></i>'
        # 图例排在第 48 个目标之后，密集页也必须完整检查。
        for i in range(60)
    )
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  html,body{{margin:0;padding:0;width:100%;height:100%;background:#111;}}
  .deck-stage{{width:1280px;height:720px;position:relative;overflow:hidden;}}
  .slide{{width:1280px;height:720px;position:relative;box-sizing:border-box;padding:64px;{bg_css}font-family:sans-serif;}}
  .num{{font-size:96px;font-weight:700;color:#1D2A38;line-height:1.1;margin:0;}}
  .detail{{font-size:30px;color:#555049;margin:24px 0 0;max-width:600px;}}
  .legend{{position:absolute;left:64px;bottom:48px;font-size:24px;color:#5B554D;}}
  .seats{{position:absolute;right:80px;top:160px;width:360px;}}
</style>
</head>
<body>
<main class="deck-stage">
  <section class="slide is-active" data-slide="1">
    <h1 class="num">24 人</h1>
    <p class="detail">21 时至 22 时，东厅在座人数净减 28 人。</p>
    <div class="seats">{seats}</div>
    <div class="legend" data-yf-legend="1">实心为在座，空框为空座（每格 1 席）</div>
  </section>
</main>
</body>
</html>
"""


class V2150BrowserBackgroundTests(unittest.TestCase):
    """共享单次 Chromium 启动，按调用复用浏览器（独立 context 100% 隔离，免 2 次重复冷启）。"""

    _pw = None
    _browser = None

    @classmethod
    def setUpClass(cls) -> None:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            raise unittest.SkipTest("浏览器背景采样测试需要 Playwright。")
        cls._pw = sync_playwright().start()
        try:
            cls._browser = verify_deck._launch_chromium(
                cls._pw,
                headless=True,
                args=[
                    "--no-sandbox",
                    "--disable-gpu-sandbox",
                    "--disable-dev-shm-usage",
                    "--headless=new",
                    "--hide-scrollbars",
                ],
                executable_path=verify_deck.find_chrome_binary(),
                discover_system=False,
            )
        except Exception as exc:
            cls._pw.stop()
            cls._pw = None
            raise unittest.SkipTest(str(exc))

    @classmethod
    def tearDownClass(cls) -> None:
        if cls._browser is not None:
            cls._browser.close()
            cls._browser = None
        if cls._pw is not None:
            cls._pw.stop()
            cls._pw = None

    def test_pseudo_background_and_translucent_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            css = """
              .slide::before{content:'';position:absolute;inset:0;background:linear-gradient(white,#eee)}
              .num{position:relative;color:white}
              .muted{opacity:.2;position:absolute;left:60px;top:320px;color:black;font-size:32px}
              .detail{position:relative;background:linear-gradient(black,#111);color:rgba(255,255,255,.2)}
            """
            path = root / "layers.html"
            html = _build_control_html(noisy=False).replace("</style>", css + "</style>")
            nested = '<div class="muted"><span>淡色图注</span><span style="opacity:0">隐藏内容</span></div>'
            path.write_text(html.replace("</section>", nested + "</section>"), encoding="utf8")
            report = verify_deck.capture_html_slides(
                path, 1, root / "out", width=1280, height=720, browser=self._browser
            )
            hits = {item["text"] for item in report["background_risks"]}
            self.assertIn("24 人", hits)
            self.assertIn("淡色图注", hits)
            self.assertNotIn("隐藏内容", hits)
            self.assertIn("21 时至 22 时，东厅在座人数净减 28 人。", hits)

    def test_solid_page_uses_zero_extra_renders_and_striped_page_pinpoints_line_legend_and_detail(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            solid_html = root / "solid.html"
            noisy_html = root / "noisy.html"
            solid_html.write_text(_build_control_html(noisy=False), encoding="utf-8")
            noisy_html.write_text(_build_control_html(noisy=True), encoding="utf-8")

            res_solid = verify_deck.capture_html_slides(
                solid_html, 1, root / "out_solid", width=1280, height=720, browser=self._browser
            )
            res_noisy = verify_deck.capture_html_slides(
                noisy_html, 1, root / "out_noisy", width=1280, height=720, browser=self._browser
            )

            # 1. 纯色页零额外背景渲染，不无条件双倍截图
            self.assertEqual(res_solid["background_audit_stats"]["extra_renders"], 0)
            self.assertEqual(res_solid["background_risks"], [])

            # 2. 加斜纹后按需触发 1 次背景采样，落盘背景图并精准定位空座轮廓(line)、图例(legend)与变化说明(text)
            self.assertEqual(res_noisy["background_audit_stats"]["extra_renders"], 1)
            self.assertTrue((root / "out_noisy" / "html-s1-bg.png").is_file())
            roles = {r["role"] for r in res_noisy["background_risks"]}
            self.assertIn("line", roles, res_noisy["background_risks"])
            self.assertIn("legend", roles, res_noisy["background_risks"])
            self.assertIn("text", roles, res_noisy["background_risks"])
            for r in res_noisy["background_risks"]:
                self.assertEqual(r["status"], "low_contrast")
                self.assertIsNotNone(r["min_contrast"])
                self.assertLess(r["min_contrast"], r["threshold"])
                self.assertTrue(r["suggestion"])


if __name__ == "__main__":
    unittest.main()
