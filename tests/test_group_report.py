"""从实际入口验收圆窗锚点、原生文字和两段收尾。"""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation

from tests._inproc import call_main, load_script_module

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "assets/group-report/example.json"
SCRIPT = ROOT / "scripts/group_report.py"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
N = {"p": P, "a": A, "m": "http://schemas.openxmlformats.org/markup-compatibility/2006",
     "morph": "http://schemas.microsoft.com/office/powerpoint/2015/09/main"}


class GroupReportTests(unittest.TestCase):
    def setUp(self):
        ctx = TemporaryDirectory()
        self.addCleanup(ctx.cleanup)
        self.scratch = Path(ctx.name)

    def cli(self, source, output, *flags, subproc: bool = False):
        argv = ["--in", str(source), "--out", str(output), *flags]
        if subproc:
            return subprocess.run([sys.executable, "-X", "utf8", "-B", str(SCRIPT), *argv],
                                  capture_output=True, encoding="utf-8", timeout=40)
        mod = load_script_module(SCRIPT, "yf_group_report")
        return call_main(mod.main, argv)

    def structure(self, result):
        with ZipFile(result) as package:
            self.assertIsNone(package.testzip())
            return [etree.fromstring(package.read(f"ppt/slides/slide{i}.xml")) for i in range(1, 11)]

    def test_real_entry_outputs_editable_presentation_and_delayed_closing(self):
        output = self.scratch / "课程演示.pptx"
        # 保留 1 个完整端到端 CLI subprocess 黑盒冒烟
        proc = self.cli(EXAMPLE, output, subproc=True)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        report = json.loads(proc.stdout)
        self.assertEqual(report["slides"], 10)
        self.assertEqual(report["morph_pages"], [2, 3, 4, 6, 8])
        self.assertEqual(report["closing_pages"], [9, 10])
        self.assertEqual(report["closing_mode"], "delayed-fade")
        example = json.loads(EXAMPLE.read_bytes())
        deck = Presentation(output)
        self.assertEqual(len(deck.slides), 10)
        self.assertTrue(all(slide.has_notes_slide for slide in deck.slides))
        self.assertEqual({shape.text for shape in deck.slides[0].shapes if shape.has_text_frame}
                         & {example["title"], example["subtitle"]}, {example["title"], example["subtitle"]})
        for page, beat in zip((8, 9), example["closing"]):
            shapes = [shape for shape in deck.slides[page].shapes if shape.has_text_frame]
            self.assertTrue({beat["title"], beat["text"]}.issubset({shape.text for shape in shapes}))

        xml = self.structure(output)
        for number in report["morph_pages"]:
            previous, current = xml[number-2:number]
            hits = lambda s: {e.get("name") for e in s.xpath(".//p:cNvPr", namespaces=N)
                              if e.get("name", "").startswith("!!圆窗")}
            self.assertTrue(hits(previous) & hits(current))
            self.assertTrue(current.xpath("m:AlternateContent/m:Choice/p:transition/morph:morph", namespaces=N))
            self.assertTrue(current.xpath("m:AlternateContent/m:Fallback/p:transition/p:fade", namespaces=N))
        window = [shape for shape in deck.slides[0].shapes if shape.name == "!!圆窗1-画面"][0]
        overview = [shape for shape in deck.slides[1].shapes if shape.name == window.name][0]
        self.assertGreater(window.width, overview.width)
        self.assertEqual(xml[0].xpath("string(.//p:pic/p:spPr/a:prstGeom/@prst)", namespaces=N), "ellipse")
        for closing in xml[-2:]:
            timing = closing.find("p:timing", N)
            targets = set(timing.xpath(".//p:spTgt/@spid", namespaces=N))
            names = {part.get("id"):part.get("name") for part in closing.xpath(".//p:cNvPr", namespaces=N)}
            self.assertEqual({names[target] for target in targets}, {"收尾标题", "收尾短句"})
            delays = timing.xpath(".//p:cTn[@presetClass='entr']/p:stCondLst/p:cond/@delay", namespaces=N)
            self.assertEqual([int(v) for v in delays], [520, 680])

    def test_static_keeps_all_text_pages_and_omits_motion(self):
        output = self.scratch / "静态版.pptx"
        proc = self.cli(EXAMPLE, output, "--static")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(json.loads(proc.stdout)["morph_pages"], [])
        self.assertEqual(json.loads(proc.stdout)["closing_mode"], "static")
        for slide in self.structure(output):
            self.assertFalse(slide.xpath(".//p:transition|p:timing", namespaces=N))
        self.assertEqual(len(Presentation(output).slides), 10)

    def test_four_chapters_and_full_three_item_pages_without_photos(self):
        plan = json.loads(EXAMPLE.read_bytes())
        plan.pop("image")
        plan["chapters"].append(plan["chapters"][0].copy())
        for chapter in plan["chapters"]:
            chapter.pop("image", None)
            chapter["points"] = chapter["points"][:2] + [{"title": "复核", "text": "一" * 46}]
        for beat in plan["closing"]:
            beat.pop("image")
        fixture = self.scratch / "四章.json"
        fixture.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
        output = self.scratch / "四章无图.pptx"
        result = self.cli(fixture, output)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(json.loads(result.stdout)["closing_pages"], [11, 12])
        deck = Presentation(output)
        self.assertEqual(len(deck.slides), 12)
        self.assertIn("一" * 46, {shape.text for shape in deck.slides[3].shapes if shape.has_text_frame})
        self.assertTrue(all(not shape._element.tag.endswith("}pic")
                            for s in deck.slides for shape in s.shapes))

    def test_bad_config_preserves_existing_output_and_inputs(self):
        sample = json.loads(EXAMPLE.read_bytes())
        sample["closing"] = [{"title": "只有一段", "text": "校验失败"}]
        source = self.scratch / "无效配置.json"
        source.write_text(json.dumps(sample, ensure_ascii=False), encoding="utf-8")
        output = self.scratch / "现有稿.pptx"
        output.write_bytes(b"keep")
        result = self.cli(source, output)
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("closing", result.stderr)
        self.assertEqual(output.read_bytes(), b"keep")

        before = EXAMPLE.read_bytes()
        result = self.cli(EXAMPLE, EXAMPLE)
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(EXAMPLE.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
