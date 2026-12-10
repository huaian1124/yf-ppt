"""从正常入口检查连续联动、可编辑内容和放映时序。"""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation

SKILL = Path(__file__).resolve().parents[1]
SCRIPT = SKILL / "scripts/native_motion.py"
EXAMPLE = SKILL / "assets/high-motion/native-example.json"
NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}


class NativeMotionTests(TestCase):
    def test_normal_entry_writes_ten_editable_slides_and_nine_geometric_transitions(self):
        with TemporaryDirectory() as scratch:
            output = Path(scratch) / "sample.pptx"
            result = subprocess.check_output([sys.executable, "-X", "utf8", str(SCRIPT), "--in", str(EXAMPLE),
                                              "--out", str(output), "--auto"], encoding="utf-8", timeout=25)
            report = json.loads(result)
            self.assertEqual((report["slides"], report["native_morph"], report["video"]), (10, 9, 0))
            deck = Presentation(output)
            self.assertEqual((deck.slide_width, deck.slide_height), (12192000, 6858000))
            with ZipFile(output) as z:
                media = [name for name in z.namelist() if name.startswith("ppt/media/")]
                self.assertTrue(media and all(Path(path).suffix in (".jpg", ".png") for path in media))
                self.assertLessEqual(len(media), 4)
                self.assertLess(output.stat().st_size, 5_000_000)
                old = {}
                petal_order = []
                for page, slide in enumerate(deck.slides, 1):
                    with self.subTest(page=page):
                        self.assertGreaterEqual(sum(s.has_text_frame and bool(s.text) for s in slide.shapes), 3)
                        self.assertTrue(slide.has_notes_slide)
                        root = etree.fromstring(z.read(f"ppt/slides/slide{page}.xml"))
                        self.assertFalse(root.xpath(".//*[local-name()='video' or local-name()='videoFile' or local-name()='media']"))
                        matched = [s for s in slide.shapes if s.name.startswith("!!")]
                        self.assertEqual(len(matched), len({s.name for s in matched}))
                        now = {s.name: (s.shape_type, s.left, s.top, s.width, s.height, s.rotation) for s in matched}
                        if 3 <= page <= 7:
                            for name in ("!!光点", "!!悬线"):
                                self.assertIn(name, now)
                                if page > 3:
                                    self.assertEqual(now[name][0], old[name][0])
                                    self.assertNotEqual(now[name][1:], old[name][1:])
                        if page == 2:
                            petal_order = [name for name in now if name.startswith(("!!外圆环", "!!内圆环"))]
                            self.assertEqual(len(petal_order), 8)
                        elif page == 3:
                            self.assertEqual([name for name in now if name in petal_order], petal_order)
                        if page > 1:
                            motion = root.find("./mc:AlternateContent/mc:Choice/p:transition", NS)
                            self.assertEqual(motion.find("p159:morph", NS).get("option"), "byObject")
                            self.assertIsNotNone(root.find("./mc:AlternateContent/mc:Fallback/p:transition/p:push", NS))
                            moved = [name for name in old.keys() & now.keys()
                                     if old[name][0] == now[name][0] and old[name][1:] != now[name][1:]]
                            self.assertGreaterEqual(len(moved), 3)
                            self.assertTrue(any(not name.startswith(("!!主标题", "!!主题", "!!一句", "!!标题")) for name in moved))
                            if page < 10:
                                self.assertGreater(int(motion.get("advTm")), 1000)
                            else:
                                self.assertIsNone(motion.get("advTm"))
                        old = now

    def test_wrong_input_can_never_replace_source(self):
        with TemporaryDirectory() as scratch:
            protected = Path(scratch) / "source.pptx"
            config = Path(scratch) / "plan.json"
            protected.write_bytes(b"keep-me")
            data = json.loads(EXAMPLE.read_text(encoding="utf-8-sig"))
            data["images"] = [str(protected), str(EXAMPLE.parent / "basalt-dawn.jpg")]
            config.write_text(json.dumps(data,ensure_ascii=False),encoding="utf-8")
            result = subprocess.run([sys.executable,"-X","utf8",str(SCRIPT),"--in",str(config),"--out",str(protected)],
                                    capture_output=True,encoding="utf-8",timeout=15)
            self.assertEqual(result.returncode, 2)
            self.assertIn("输入文件分开", result.stderr)
            self.assertEqual(protected.read_bytes(), b"keep-me")
