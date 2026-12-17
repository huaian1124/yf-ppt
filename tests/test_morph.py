from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

try:
    from lxml import etree
    import numpy as np
    from PIL import Image
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Inches

    HAVE_RUNTIME = True
except ImportError:
    HAVE_RUNTIME = False

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts" / "morph"
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


@unittest.skipUnless(HAVE_RUNTIME, "Morph 测试需要 python-pptx、Pillow 和 NumPy。")
class MorphTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def run_tool(self, script, *args, success=True):
        from tests._inproc import call_script_argv
        if script == "tight.py":
            # tight.py 顶层直接调 clean_bg.main(tight=True)
            from tests._inproc import load_script_module
            clean_mod = load_script_module(SCRIPTS / "clean_bg.py")
            old_argv = sys.argv
            sys.argv = [str(SCRIPTS / script), *map(str, args)]
            import io
            from contextlib import redirect_stderr, redirect_stdout
            out, err = io.StringIO(), io.StringIO()
            code = 0
            try:
                with redirect_stdout(out), redirect_stderr(err):
                    try:
                        clean_mod.main(tight=True)
                    except SystemExit as exc:
                        code = 0 if exc.code is None else (exc.code if isinstance(exc.code, int) else 1)
                        if not isinstance(exc.code, (type(None), int)):
                            err.write(str(exc.code))
            finally:
                sys.argv = old_argv
            from types import SimpleNamespace
            result = SimpleNamespace(returncode=code, stdout=out.getvalue(), stderr=err.getvalue())
        else:
            result = call_script_argv(SCRIPTS / script, [*map(str, args)])
        if success:
            self.assertEqual(result.returncode, 0, result.stderr + result.stdout)
            return json.loads(result.stdout)
        self.assertNotEqual(result.returncode, 0, result.stdout)
        return result

    def sample(self):
        source = self.root / "原稿.pptx"
        deck = Presentation()
        deck.slide_width, deck.slide_height = 12192000, 6858000
        for i in range(3):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            title = slide.shapes.add_textbox(Inches(1), Inches(.3), Inches(7), Inches(.5))
            title.name, title.text = "标题", f"第 {i + 1} 页"
            for left, top in [(5, 2.05), (1, 2), (1, 3)]:
                body = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(3), Inches(.5))
                body.text = f"内容 {left} {top}"
            group = slide.shapes.add_group_shape()
            group.name = "项目页脚"
            line = group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(7), Inches(11), 12700)
            line.name = "基准线"
            page = group.shapes.add_textbox(Inches(12), Inches(6.9), Inches(.3), Inches(.3))
            page.text = str(i + 1)
            slide.notes_slide.notes_text_frame.text = f"讲稿 {i}"
            old = OxmlElement("p:transition")
            old.set("spd", "fast")
            old.append(OxmlElement("p:push"))
            slide._element.append(old)
            slide._element.append(OxmlElement("p:extLst"))
            if i == 1:
                slide._element.set("show", "0")
        deck.save(source)
        return source

    def test_native_morph_preserves_hidden_page_text_and_relationships(self):
        source = self.sample()
        diagnosis = self.run_tool("diagnose.py", "--in", source)
        self.assertEqual(diagnosis["visible_count"], 2)
        self.assertEqual(diagnosis["slides"][0]["transition"]["type"], "push")
        ring = self.root / "环.png"
        Image.new("RGBA", (60, 42), (16, 120, 180, 80)).save(ring)
        config = self.root / "morph.json"
        config.write_text(json.dumps({
            "total_pages": 2, "durations": {"3": 1234},
            "ring": {"asset": ring.name, "default": [1500, 300, 700], "variants": [[0, 0, -12, 1]]},
            "footer_group_name": "项目页脚", "exclude_entrance": {"default": ["标题"]},
        }, ensure_ascii=False), encoding="utf-8")
        before = source.read_bytes()
        build = self.run_tool("build.py", "--in", source, "--config", config)
        new = Path(build["output"])
        self.assertNotEqual(source, new)
        self.assertEqual(source.read_bytes(), before)
        report = self.run_tool("verify.py", "--orig", source, "--new", new)
        self.assertTrue(report["ok"])
        self.assertEqual(report["hidden_pages"], [2])
        with ZipFile(new) as archive:
            self.assertEqual(archive.namelist()[0], "[Content_Types].xml")
            slides = [etree.fromstring(archive.read(f"ppt/slides/slide{i}.xml")) for i in (1, 2, 3)]
            self.assertEqual(len([n for n in archive.namelist() if n.startswith("ppt/media/")]), 1)
        first = slides[0]
        names = [etree.QName(n).localname for n in first]
        self.assertLess(names.index("AlternateContent"), names.index("timing"))
        self.assertLess(names.index("timing"), names.index("extLst"))
        self.assertEqual(first.nsmap["p14"], NS["p14"])
        self.assertEqual(first.xpath("string(.//p159:morph/@option)", namespaces=NS), "byObject")
        self.assertEqual(first.xpath("string(.//mc:Fallback/p:transition/@spd)", namespaces=NS), "slow")
        self.assertEqual(slides[-1].xpath("string(.//p:transition/@p14:dur)", namespaces=NS), "1234")
        self.assertEqual(
            first.xpath('.//p:cTn[@presetID="42"]/p:stCondLst/p:cond/@delay', namespaces=NS), ["150", "260", "370"]
        )
        self.assertEqual(
            first.xpath('.//p:anim[p:cBhvr/p:attrNameLst/p:attrName="ppt_y"]//p:strVal/@val', namespaces=NS),
            ["#ppt_y+0.03", "#ppt_y"] * 3,
        )
        self.assertEqual(first.xpath('.//p:bldP/@animBg', namespaces=NS), ["1"] * 3)
        last = slides[-1]
        bar_id = last.xpath('string(.//p:cNvPr[@name="!!进度条"]/@id)', namespaces=NS)
        self.assertEqual(last.xpath('string(.//p:animEffect[@transition="out"]//p:spTgt/@spid)', namespaces=NS), bar_id)
        self.assertTrue(bar_id)
        self.assertEqual(
            first.xpath('string(p:cSld/p:spTree/p:sp[p:nvSpPr/p:cNvPr/@name="!!页脚线"]/p:spPr/a:xfrm/a:off/@y)',
                        namespaces=NS), "6400800",
        )
        click = self.root / "逐条.pptx"
        self.run_tool("build.py", "--in", source, "--config", config, "--out", click, "--click-mode")
        with ZipFile(click) as archive:
            slide = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
            self.assertEqual(len(slide.xpath('.//p:cTn[@nodeType="clickEffect"]', namespaces=NS)), 3)
        self.run_tool("build.py", "--in", source, "--config", config, "--out", source, success=False)
        self.assertEqual(source.read_bytes(), before)

        corrupt = self.root / "失效关系.pptx"
        with ZipFile(new) as archive, ZipFile(corrupt, "w") as bad:
            for member in archive.infolist():
                data = archive.read(member)
                if member.filename == "ppt/slides/_rels/slide1.xml.rels":
                    rels = etree.fromstring(data)
                    next(rel for rel in rels if rel.attrib["Type"].endswith("/image")).set(
                        "Target", "../media/missing.png"
                    )
                    data = etree.tostring(rels)
                bad.writestr(member, data)
        check = self.run_tool("verify.py", "--orig", source, "--new", corrupt, success=False)
        self.assertIn("missing.png", json.loads(check.stdout)["relationship_errors"][0])

    def test_background_assets_are_aligned_and_outside_pixels_are_preserved(self):
        h, w = 288, 384
        x, y = np.meshgrid(np.arange(w), np.arange(h))
        background = np.stack([60 + x / 8, 80 + y / 6, 110 + x / 16 + y / 14], axis=2).astype("uint8")
        dirty = background.copy()
        dirty[125:165, 166:220] = (220, 15, 25)
        original = self.root / "背景.png"
        Image.fromarray(dirty).save(original)
        regions = self.root / "区域.json"
        regions.write_text('[[166,125,54,40]]', encoding="utf-8")
        cleaned = self.root / "净底.png"
        tight = self.root / "局部净底.png"
        self.run_tool("clean_bg.py", "--in", original, "--regions", regions, "--out", cleaned)
        self.run_tool("tight.py", "--in", original, "--regions", regions, "--out", tight, "--threshold", "25")
        for path in (cleaned, tight):
            data = np.asarray(Image.open(path))
            self.assertTrue(np.array_equal(data[0, 0], background[0, 0]))
            self.assertLess(abs(data[140, 185].astype(float) - background[140, 185]).max(), 3)
        plain = self.root / "原底.png"
        Image.fromarray(background).save(plain)
        subject = self.root / "透明主体.png"
        jobs = self.root / "图片.json"
        jobs.write_text(json.dumps([{"mode": "cutout", "src": original.name, "old_bg": plain.name,
                                     "out": subject.name}], ensure_ascii=False), encoding="utf-8")
        self.run_tool("prep_assets.py", "--config", jobs)
        with Image.open(subject) as image:
            self.assertEqual(image.getpixel((0, 0))[3], 0)
            self.assertEqual(image.getpixel((185, 140)), (220, 15, 25, 255))
        output = self.root / "光环.png"
        self.run_tool("ring.py", "--out", output)
        with Image.open(output) as image:
            self.assertEqual((image.mode, image.size), ("RGBA", (1800, 1260)))
            self.assertEqual(image.getpixel((0, 0))[3], 0)
            self.assertGreater(image.getchannel("A").getextrema()[1], 140)
