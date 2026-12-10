"""覆盖 v1.16.0 新增 motion_kit、多样化转场、原生旋转、1080p120 预烘焙暗角与门禁升维的单元测试。"""
from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "engine/scripts"))

from build import add_editable_details
from html_to_pptx import _apply_slide_timing, _apply_slide_transition
from motion_kit import apply_deck_motion_layers
from motion_kit.ooxml import add_gradient_scrim, add_open_orbit_ring, add_quad_split_ring
from verify_first_draft import audit

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}


class MotionKitAndV116Tests(unittest.TestCase):
    def setUp(self):
        ctx = TemporaryDirectory()
        self.addCleanup(ctx.cleanup)
        self.tmp = Path(ctx.name)

    def _sample_images(self) -> list[Path]:
        paths = []
        for idx, color in enumerate(((15, 34, 52), (48, 72, 95), (210, 96, 24), (24, 92, 86)), 1):
            p = self.tmp / f"img{idx}.jpg"
            Image.new("RGB", (640, 360), color).save(p, quality=90)
            paths.append(p)
        return paths

    def test_quad_ring_usebgfill_has_4_paths_no_nofill_and_shadow(self):
        deck = Presentation()
        deck.slide_width, deck.slide_height = 12192000, 6858000
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        ring = add_quad_split_ring(
            slide, 960, 540, 760, rot_deg=-90.0, name="!!ring_2",
            use_bg_fill=True, shadow="deep-slot",
        )
        el = ring._element
        self.assertEqual(el.get("useBgFill"), "1")
        self.assertIsNone(el.find("p:spPr/a:noFill", NS))
        self.assertIsNone(el.find("p:spPr/a:solidFill", NS))
        paths = el.findall("p:spPr/a:custGeom/a:pathLst/a:path", NS)
        self.assertEqual(len(paths), 4)
        self.assertEqual(round(ring.rotation), 270)
        self.assertIsNotNone(el.find("p:spPr/a:effectLst/a:outerShdw", NS))

    def test_behind_z_order_places_motion_layer_above_fullbleed_bg_rect_and_below_text(self):
        deck = Presentation()
        deck.slide_width, deck.slide_height = 12192000, 6858000
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        bg_rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, deck.slide_width, deck.slide_height)
        bg_rect.name = "Rectangle 1"
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        tb.text = "正文标题"
        cursor = [-1]
        orbit = add_open_orbit_ring(slide, 1500, 500, 400, name="!!orbit-cring", z="behind", behind_cursor=cursor)
        sp_tree = list(slide.shapes._spTree)
        self.assertLess(sp_tree.index(bg_rect._element), sp_tree.index(orbit._element))
        self.assertLess(sp_tree.index(orbit._element), sp_tree.index(tb._element))

    def test_diverse_transitions_and_blinds_cinema_timing_xml(self):
        deck = Presentation()
        s1 = deck.slides.add_slide(deck.slide_layouts[6])
        s2 = deck.slides.add_slide(deck.slide_layouts[6])
        tb = s2.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        tb.text = "目录条目"
        self.assertEqual(_apply_slide_transition(s2, "prism", 780), "prism")
        self.assertIsNotNone(s2._element.find("mc:AlternateContent/mc:Choice/p:transition/p14:prism", NS))
        count = _apply_slide_timing(
            s2,
            [{"spid": tb.shape_id, "anim": "blinds-h", "order": 1, "delay_ms": 650, "dur_ms": 600}],
            {"enter": 600, "stagger": 80},
        )
        self.assertEqual(count, 1)
        fx = s2._element.find(".//p:animEffect", NS)
        self.assertEqual(fx.get("filter"), "blinds(horizontal)")

    def test_motion_layers_edge_rotor_dedups_media_and_passes_audit_v2(self):
        imgs = self._sample_images()
        rels = [p.name for p in imgs]
        deck = Presentation()
        deck.slide_width, deck.slide_height = 12192000, 6858000
        # 4 页：P1 闭锁预备态 -> P2 差速逆旋展开 -> P3 右缘展翼拨轮 -> P4 右缘 6% 细弧轨 + 原生折线图(含 % 格式)
        for i in range(4):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            if i >= 1:
                tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
                tb.text = f"第 {i + 1} 页核心结论"
            if i >= 1:
                _apply_slide_transition(slide, "morph", 960)
        raw_path = self.tmp / "deck.pptx"
        deck.save(raw_path)

        meta = {
            "canvas": [1920, 1080],
            "slides": [
                {"title": "闭锁", "motion_layers": [
                    {"type": "bg_dim", "alpha": 0.34},
                    {"type": "aperture_rings", "mode": "locked", "cx": 960, "cy": 540, "outer_d": 760},
                ]},
                {"title": "封面", "motion_layers": [
                    {"type": "bg_dim", "alpha": 0.28},
                    {"type": "aperture_rings", "mode": "expanded", "cx": 1220, "cy": 540, "outer_d": 900},
                    {"type": "orbit_ring", "cx": 1220, "cy": 540, "d": 320, "rot": 15},
                ]},
                {"title": "章切", "motion_layers": [
                    {"type": "edge_rotor", "state": "wing", "step": 0, "images": rels},
                    {"type": "orbit_ring", "cx": 1520, "cy": 420, "d": 220, "rot": 110},
                ]},
                {
                    "title": "实证",
                    "motion_layers": [
                        {"type": "edge_rotor", "state": "rail", "step": 1, "images": rels},
                        {"type": "orbit_ring", "cx": 1480, "cy": 380, "d": 180, "rot": 195},
                        {"type": "gradient_scrim", "direction": "left", "span": 0.55, "alpha": 0.58},
                    ],
                    "charts": [{
                        "id": "rate", "type": "line", "title": "成功率",
                        "box": [720, 320, 960, 520],
                        "categories": ["V1", "V2", "V3"],
                        "series": [{"name": "成功率", "values": [54.0, 82.0, 91.5], "color": "EA580C"}],
                        "number_format": '0.0"%"', "line_width_pt": 3.2, "marker_size": 9,
                    }],
                },
            ],
        }
        add_editable_details(raw_path, meta, self.tmp)
        report = audit(raw_path)
        self.assertTrue(report["ok"], report["errors"])
        self.assertGreaterEqual(report["quality"]["hero_morph_ratio"], 0.99)
        self.assertGreaterEqual(report["quality"]["rotated_morph_pairs"], 3)
        self.assertTrue(report["quality"]["fps120_ready"])
        with ZipFile(raw_path) as zf:
            media = [n for n in zf.namelist() if n.startswith("ppt/media/")]
            # 2 页共用同 1 张 edge_rotor PNG，ZIP 内必须去重只存 1 份
            self.assertEqual(len(media), 1)
            chart_xml = etree.fromstring(zf.read("ppt/charts/chart1.xml"))
            num_fmts = [el.get("formatCode") for el in chart_xml.xpath(".//c:numFmt", namespaces=NS)]
            self.assertIn('0.0"%"', num_fmts)

    def test_group_report_cinema_style_rotates_all_chapters_and_uses_gradient_scrim(self):
        out = self.tmp / "cinema_report.pptx"
        proc = subprocess.run(
            [sys.executable, "-X", "utf8", str(ROOT / "scripts/group_report.py"),
             "--in", str(ROOT / "assets/group-report/example.json"), "--out", str(out), "--style", "cinema"],
            capture_output=True, encoding="utf-8", timeout=40,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        res = json.loads(proc.stdout)
        self.assertEqual(res["style"], "cinema")
        self.assertEqual(res["closing_mode"], "cinema-fade")
        # 3 章共 10 页，除封底 9/10 外第 2..8 页全部保持连续 Morph（无断链）
        self.assertEqual(res["morph_pages"], [2, 3, 4, 5, 6, 7, 8])
        deck = Presentation(out)
        # 检查最后两页采用渐隐暗晕而非实心黑墙
        scrim = [s for s in deck.slides[-1].shapes if s.name == "!!收尾渐隐暗晕"][0]
        self.assertIsNotNone(scrim._element.find("p:spPr/a:gradFill", NS))

    def test_video_1080p120_with_baked_left_scrim_and_parallel_delayed_text(self):
        ffmpeg = os.environ.get("YF_PPT_FFMPEG") or shutil.which("ffmpeg")
        ffprobe = os.environ.get("YF_PPT_FFPROBE") or shutil.which("ffprobe")
        if not ffmpeg or not ffprobe:
            self.skipTest("1080p120 预烘焙暗角烟测需要 ffmpeg 和 ffprobe。")
        src = self.tmp / "src120.mp4"
        out = self.tmp / "out120.mp4"
        poster = self.tmp / "poster120.png"
        subprocess.run(
            [ffmpeg, "-nostdin", "-v", "error", "-f", "lavfi", "-i",
             "color=c=#90C8F0:s=1920x1080:r=120", "-frames:v", "24", "-c:v", "libx264", "-preset", "ultrafast", str(src)],
            check=True, timeout=30,
        )
        proc = subprocess.run(
            [sys.executable, "-X", "utf8", str(ROOT / "scripts/cinematic/video.py"),
             "--in", str(src), "--out", str(out), "--poster", str(poster),
             "--preset", "1080p120", "--scrim-left", "0.60", "--ffmpeg", ffmpeg, "--ffprobe", ffprobe],
            capture_output=True, encoding="utf-8", timeout=60,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr + proc.stdout)
        rep = json.loads(proc.stdout)
        self.assertEqual((rep["preset"], rep["fps"], rep["size"]), ("1080p120", 120, [1920, 1080]))
        with Image.open(poster) as im:
            left_luma = sum(im.getpixel((40, 540))[:3]) / 3
            right_luma = sum(im.getpixel((1800, 540))[:3]) / 3
            # 预烘焙左羽化暗角后左侧亮度必须显著低于右侧，且右边缘保持原始高通透亮度
            self.assertLess(left_luma, right_luma * 0.6)


if __name__ == "__main__":
    unittest.main()
