"""v2.11.0 组图增量、导出保护及离线网页回归。"""
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "engine" / "scripts"))
import export_images as images
from scripts import build


class ExportTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.deck = Path(tmp.name).resolve()
        self.refs = self.deck / "assets/reference"
        self.refs.mkdir(parents=True)
        self.meta = self.deck / "yf-deck.json"
        self.meta.write_text('{"slides":[{},{}]}', encoding="utf8")
        self.one, self.two = self.refs / "s1.png", self.refs / "s2.png"
        self.archive = self.deck / "dist/images.zip"
        self.pages = self.deck / "dist/images"
        self.receipt = images.zip_receipt_path(self.archive)
        self.paint(self.one, "red")
        self.paint(self.two, "blue")

    @staticmethod
    def paint(path, color):
        Image.new("RGB", (1920, 1080), color).save(path)

    def export(self, **kwargs):
        return images.export_deck_images(self.deck, ratio="16:9", **kwargs)

    def test_incremental_and_missing_output(self):
        self.export()
        save = Image.Image.save
        with patch.object(Image.Image, "save", side_effect=AssertionError("未修改时不应重新编码")):
            self.export()
        self.paint(self.two, "green")
        with patch.object(Image.Image, "save", autospec=True, side_effect=save) as encode:
            self.export()
            self.assertEqual([Path(c.args[1]).name for c in encode.call_args_list], ["02.png"])
        (self.pages / "01.png").unlink()
        self.export()
        with zipfile.ZipFile(self.archive) as z:
            self.assertEqual(z.namelist(), ["01.png", "02.png"])
            for name in z.namelist():
                self.assertEqual(z.read(name), (self.pages / name).read_bytes())
        with Image.open(self.pages / "02.png") as im:
            self.assertEqual(im.getpixel((0, 0)), (0, 128, 0))

    def test_cache_version_and_input_validation(self):
        self.export()
        for key, value in (("encoder", "old"), ("inputs", [None]), ("input_digest", "old")):
            row = json.loads(self.receipt.read_bytes())
            row[key] = value
            self.receipt.write_text(json.dumps(row), encoding="utf8")
            with patch.object(Image.Image, "save", side_effect=OSError("应当重新编码")):
                with self.assertRaisesRegex(OSError, "应当重新编码"):
                    self.export()
            self.export()

    def test_parallel_failure_preserves_download(self):
        self.export()
        files = [self.archive, self.receipt, *self.pages.glob("*.png")]
        old = [p.read_bytes() for p in files]
        self.paint(self.one, "orange")
        self.paint(self.two, "pink")
        with patch.object(Image.Image, "save", side_effect=OSError("写入失败")):
            with self.assertRaisesRegex(OSError, "写入失败"):
                self.export()
        self.assertEqual(old, [p.read_bytes() for p in files])
        self.assertFalse(list(self.archive.parent.glob(".yf-images-stage-*")))

    def test_manual_zip_preserved(self):
        self.export()
        self.archive.write_bytes(b"manual")
        with self.assertRaisesRegex(ValueError, "压缩包"):
            self.export()
        self.assertEqual(self.archive.read_bytes(), b"manual")

    def test_partial_export_requires_independent_destinations(self):
        self.export()
        prior = self.archive.read_bytes()
        with self.assertRaisesRegex(ValueError, "局部导出"):
            self.export(inputs=[self.two])
        result = self.export(inputs=[self.two], out_dir=self.deck / "selected", out_zip=self.deck / "one.zip")
        self.assertEqual(result["count"], 1)
        self.assertEqual(prior, self.archive.read_bytes())

    def test_manifest_and_directory_errors(self):
        for invalid in ("{", "[]", '{"slides":[]}', '{"slides":[{},null]}'):
            self.meta.write_text(invalid, encoding="utf8")
            with self.assertRaises(ValueError):
                self.export()
        other = self.deck / "other"
        other.mkdir()
        with self.assertRaises((FileNotFoundError, ValueError)):
            self.export(ref_dir=other)
        self.paint(other / "s2.png", "red")
        with self.assertRaisesRegex(ValueError, "不连续"):
            self.export(ref_dir=other)

    def test_reordered_or_missing_sources_hide_old_download(self):
        self.export(inputs=[self.one, self.two])
        for names in (["s2", "s1"], ["unknown1", "unknown2"]):
            meta = {"slides": [{"reference": f"assets/reference/{s}.png"} for s in names]}
            self.assertEqual(build._current_images_zip(self.deck, meta, "16:9"), (True, False))

    def test_srcset_with_commas(self):
        source = '<img srcset="data:image/png;base64,AA== 1x, s1.png 2x"><img src=s2.png>'
        html = build.offline_html(self.deck, self.refs / "index.html", source)
        self.assertIn("data:image/png;base64,AA== 1x, data:image/png;base64,", html)
        self.assertEqual(html.count("data:image/png;base64,"), 3)
        self.assertIn(' 2x"', html)
        with self.assertRaises(ValueError):
            build.offline_html(self.deck, self.refs / "index.html", '<img srcset="missing.png 2x">')

    def test_local_render_services(self):
        from http.client import HTTPConnection
        import html_to_pptx
        import verify_deck

        for engine in (html_to_pptx, verify_deck):
            with self.subTest(engine=engine.__name__):
                server, port = engine._start_static_server(self.deck)
                conn = HTTPConnection("127.0.0.1", port, timeout=5)
                try:
                    conn.request("GET", "/yf-deck.json")
                    result = conn.getresponse()
                    self.assertEqual(result.status, 200)
                    self.assertEqual(result.read(), self.meta.read_bytes())
                finally:
                    conn.close()
                    server.shutdown()
                    server.server_close()
                self.assertEqual(server.fileno(), -1)

    def test_protect_manual_pptx(self):
        web = self.deck / "web"
        web.mkdir()
        (web / "index.html").write_text("<html><body>汇报</body></html>", encoding="utf8")
        self.archive.parent.mkdir()
        for action, name in (("first-draft", "deck.pptx"), ("export", "复核.pptx")):
            target = self.archive.parent / name
            target.write_bytes(b"manual")
            with self.assertRaisesRegex(ValueError, "--out-name"):
                build.main([action, str(self.deck), "--out-name", name])
            self.assertEqual(target.read_bytes(), b"manual")

    def test_finale_reports_unshown_fields(self):
        from contextlib import redirect_stderr
        from io import StringIO
        from pptx import Presentation
        from motion_kit import apply_deck_motion_layers

        for both in (True, False):
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            layer = {"type": "smart_finale", "mode": "auto", "headline": "验收结论",
                     "actions": [{"action": "确认台数"}]}
            if both:
                layer["anchors"] = [{"label": "验收台数", "value": 128}]
            buf = StringIO()
            with redirect_stderr(buf):
                apply_deck_motion_layers(prs, {"slides": [{"motion_layers": [layer]}]}, self.deck)
            self.assertTrue(any(sh.has_text_frame and "确认台数" in sh.text for sh in slide.shapes))
            self.assertEqual("未展示 anchors" in buf.getvalue(), both)
