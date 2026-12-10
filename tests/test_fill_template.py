
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from tests._inproc import call_main, load_script_module


SKILL = Path(__file__).resolve().parents[1]
SCRIPT = SKILL / "scripts/fill_template.py"


class TemplateTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.template = self.root / "模板.html"
        self.content = self.root / "讲稿.json"
        self.out = self.root / "成品.html"

    def run_fill(self, html, values, *, subproc: bool = False):
        self.template.write_bytes(html.encode("utf-8"))
        self.content.write_text(json.dumps(values, ensure_ascii=False), encoding="utf-8")
        argv = [str(self.template), str(self.content), "--out", str(self.out)]
        if subproc:
            return subprocess.run([sys.executable, "-X", "utf8", str(SCRIPT), *argv],
                                  capture_output=True, encoding="utf-8")
        mod = load_script_module(SCRIPT, "yf_fill_template")
        return call_main(mod.main, argv)

    def test_fills_text_without_reformatting_camera_or_markup(self):
        html = ('<!doctype html>\r\n<style>.camera{perspective:850px}</style>\r\n'
                '<script>const camera = {z: 80};</script>\r\n'
                '<main><h1 class="camera" data-yf-slot="p1-title">旧标题</h1>'
                '<p data-yf-slot="p1-body">示例正文</p><span data-yf-slot="p1-data">1 万</span></main>')
        # 保留 1 个完整端到端 CLI subprocess 黑盒冒烟
        result = self.run_fill(html, {"p1-title": "海报 <一>", "p1-body": "中文 & 数字", "p1-data": "3 万"}, subproc=True)
        self.assertEqual(result.returncode, 0, result.stderr)
        expected = html.replace("旧标题", "海报 &lt;一&gt;").replace("示例正文", "中文 &amp; 数字").replace("1 万", "3 万")
        self.assertEqual(self.out.read_bytes(), expected.encode("utf-8"))
        self.assertEqual(self.template.read_bytes(), html.encode("utf-8"))

    def test_missing_values_and_nested_slots_preserve_previous_delivery(self):
        self.out.write_bytes(b"previous")
        cases = [
            ('<h1 data-yf-slot="title">旧</h1>', {}),
            ('<h1 data-yf-slot="title"><strong>旧</strong></h1>', {"title": "新"}),
            ('<h1 data-yf-slot="title">旧</h1><p data-yf-slot="title">旧</p>', {"title": "新"}),
            ('<h1 data-yf-slot="title">旧</h1>', {"title": "新", "extra": "值"}),
            ('<h1 data-yf-slot="title">旧</h1><script src="https://cdn.example/test.js"></script>', {"title": "新"}),
            ('<script data-yf-slot="title">const x = 1;</script>', {"title": "新"}),
        ]
        for html, values in cases:
            with self.subTest(html=html, values=values):
                self.assertNotEqual(self.run_fill(html, values).returncode, 0)
                self.assertEqual(self.out.read_bytes(), b"previous")

    def test_url_syntax_in_narration_is_plain_text(self):
        result = self.run_fill('<p data-yf-slot="body">旧</p>', {"body": "CSS 的 url(asset.png)"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("url(asset.png)", self.out.read_text(encoding="utf-8"))

    def test_inlines_project_assets(self):
        (self.root / "graphic.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" />', encoding="utf-8")
        result = self.run_fill('<h1 data-yf-slot="title">旧</h1><img src="graphic.svg">', {"title": "新"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn('src="data:image/svg+xml;base64,', self.out.read_text(encoding="utf-8"))


    def test_only_live_assets_are_bundled_and_slot_urls_remain_text(self):
        template = '<h1 data-yf-slot="title">旧稿示例 url(不存在.png)</h1><img src="graphic.svg">'
        (self.root / "graphic.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" />', encoding="utf-8")
        result = self.run_fill(template, {"title": "CSS 的 url(仍不存在.png) & 文稿"})
        self.assertEqual(result.returncode, 0, result.stderr)
        output = self.out.read_text(encoding="utf-8")
        self.assertNotIn("旧稿示例", output)
        self.assertIn("url(仍不存在.png) &amp; 文稿", output)
        self.assertIn('src="data:image/svg+xml;base64,', output)


if __name__ == "__main__":
    unittest.main()
