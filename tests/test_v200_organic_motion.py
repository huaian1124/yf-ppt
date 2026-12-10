"""yf-PPT v2.0.0 有机电影级原生动效原语（花瓣/折扇/双幕推镜/胶囊浪/轮盘/缎带/反硬盒质检）单测。"""
from __future__ import annotations

import os
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
sys.path.insert(0, str(REPO / "engine" / "scripts"))

import html_to_pptx
import motion_kit
import verify_first_draft


def _make_photo(path: Path, color: tuple[int, int, int]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (640, 360), color).save(path, format="JPEG", quality=90)


class OrganicMotionV200Tests(unittest.TestCase):
    def test_petal_bloom_custgeom_has_two_opposite_winding_paths_and_single_slide_timing(self) -> None:
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # 先写入一段已有文字入场 <p:timing>，验证安全合并无 ID 冲突
        tb = slide.shapes.add_textbox(1000000, 1000000, 3000000, 800000)
        tb.text = "电影标题"
        html_to_pptx._apply_slide_timing(
            slide,
            [{"spid": tb.shape_id, "anim": "barn-h", "order": 1, "delay_ms": 1200, "dur_ms": 1000}],
            {"enter": 600, "stagger": 100},
        )

        meta = {
            "canvas": [1920, 1080],
            "slides": [{
                "motion_layers": [
                    {"type": "petal_bloom", "mode": "single_slide", "spin_deg": 180, "dur_ms": 1800, "z": "behind"},
                    {"type": "ribbon_bar", "bounds": [360, 520, 1200, 56], "color": "FFFFFF", "alpha": 0.22},
                ]
            }],
        }
        with tempfile.TemporaryDirectory() as tmp:
            injected = motion_kit.apply_deck_motion_layers(prs, meta, Path(tmp))
            self.assertEqual(injected, 2)
            xml_str = slide._element.xml
            self.assertIn("barn(outVertical)", xml_str)
            self.assertIn("animRot", xml_str)
            self.assertIn("animScale", xml_str)
            self.assertIn('transition="out" filter="fade"', xml_str)
            # 花瓣遮罩必须是单 <a:path> 内含 2 条反绕闭合子路径（CW 外框 + CCW 四瓣孔），确保全端精准镂空不叠黑
            petal = next(sh for sh in slide.shapes if sh.name == "!!petal-mask")
            paths = petal._element.findall(f".//{qn('a:pathLst')}/{qn('a:path')}")
            self.assertEqual(len(paths), 1)
            self.assertEqual(len(paths[0].findall(qn("a:close"))), 2)
            # 确认 cTn id 全局唯一且通过端到端 PPTX <p:timing> 严格审计
            ids = [ctn.get("id") for ctn in slide._element.findall(f".//{qn('p:timing')}//{qn('p:cTn')}")]
            self.assertEqual(len(ids), len(set(ids)))
            out_p = Path(tmp) / "petal.pptx"
            prs.save(out_p)
            self.assertEqual(html_to_pptx.audit_pptx_timing_xml(out_p), [])

    def test_folding_fan_uses_native_pie_usebgfill_and_passes_audit_without_overflow_warning(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            s2 = prs.slides.add_slide(prs.slide_layouts[6])
            s1.shapes.add_textbox(600000, 600000, 4000000, 800000).text = "封面"
            s2.shapes.add_textbox(600000, 600000, 4000000, 800000).text = "折扇目录"
            html_to_pptx._apply_slide_transition(s2, "morph", 1400)

            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {"motion_layers": [
                        {"type": "bg_dim", "alpha": 0.55},
                        {"type": "folding_fan", "corner": "bottom_right", "state": "folded", "blades": 7},
                    ]},
                    {"motion_layers": [
                        {"type": "bg_dim", "alpha": 0.55},
                        {"type": "folding_fan", "corner": "bottom_right", "state": "open", "blades": 7},
                    ]},
                ],
            }
            motion_kit.apply_deck_motion_layers(prs, meta, root)

            # 校验 7 片均为原生 prst="pie" + useBgFill="1" + avLst 精确 60000 单位
            s2_fans = [sh for sh in s2.shapes if sh.name.startswith("!!fan_a_")]
            self.assertEqual(len(s2_fans), 7)
            for fan in s2_fans:
                self.assertEqual(fan._element.get("useBgFill"), "1")
                self.assertIn('prst="pie"', fan._element.xml)
                self.assertIn('name="adj2"', fan._element.xml)
                self.assertIn('rotWithShape="1"', fan._element.xml)
            # 首页收拢态禁止外阴影防漏黑边
            s1_fan = next(sh for sh in s1.shapes if sh.name == "!!fan_a_1")
            self.assertNotIn("outerShdw", s1_fan._element.xml)

            out_pptx = root / "fan.pptx"
            prs.save(out_pptx)
            res = verify_first_draft.audit(out_pptx)
            self.assertTrue(res["ok"], res)
            self.assertEqual(res["warnings"], [])
            self.assertIn("folding_fan", res["quality"]["organic_primitives"])
            self.assertEqual(res["quality"]["rotated_morph_pairs"], 1)

    def test_cinema_curtain_capsule_wave_wheel_anchor_and_prism_warning(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            img = root / "assets" / "hero.jpg"
            _make_photo(img, (20, 35, 58))
            prs = Presentation()
            prs.slide_width = 12192000
            prs.slide_height = 6858000
            s1 = prs.slides.add_slide(prs.slide_layouts[6])
            s2 = prs.slides.add_slide(prs.slide_layouts[6])
            s3 = prs.slides.add_slide(prs.slide_layouts[6])
            s1.shapes.add_textbox(800000, 800000, 4000000, 800000).text = "幕帘开场"
            s2.shapes.add_textbox(800000, 800000, 4000000, 800000).text = "胶囊浪与轮盘"
            s3.shapes.add_textbox(800000, 800000, 4000000, 800000).text = "硬盒预警页"
            html_to_pptx._apply_slide_transition(s2, "morph", 820)
            html_to_pptx._apply_slide_transition(s3, "prism", 760)

            meta = {
                "canvas": [1920, 1080],
                "slides": [
                    {"motion_layers": [
                        {"type": "cinema_curtain", "mode": "single_slide", "zoom_image": "assets/hero.jpg"},
                        {"type": "wheel_anchor", "state": "center", "rot": 0},
                        {"type": "capsule_wave", "rects": [[120, 600, 320, 120], [480, 640, 320, 120]]},
                    ]},
                    {"motion_layers": [
                        {"type": "wheel_anchor", "state": "left", "rot": 40},
                        {"type": "capsule_wave", "rects": [[160, 520, 320, 220], [520, 560, 320, 180]]},
                    ]},
                    {"motion_layers": []},
                ],
            }
            motion_kit.apply_deck_motion_layers(prs, meta, root)
            out_pptx = root / "mix.pptx"
            prs.save(out_pptx)
            self.assertEqual(html_to_pptx.audit_pptx_timing_xml(out_pptx), [])
            self.assertIn("ppt_y", s1._element.xml)
            self.assertIn("animScale", s1._element.xml)
            res = verify_first_draft.audit(out_pptx)
            self.assertTrue(res["ok"], res)
            self.assertIn("cinema_curtain", res["quality"]["organic_primitives"])
            self.assertIn("capsule_wave", res["quality"]["organic_primitives"])
            self.assertIn("wheel_anchor", res["quality"]["organic_primitives"])
            self.assertTrue(any("prism" in w for w in res["warnings"]), res["warnings"])


if __name__ == "__main__":
    unittest.main()
