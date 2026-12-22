"""yf-PPT v4.7.0 回归测试：Sankey/Radar 十全高阶图 + CSV/XLSX 联动、企业品牌规范 JSON 审计器、WPS/ddagrab 60fps 探针与门禁修复。"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Pt

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (str(SCRIPTS), str(ENGINE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)


class V470SankeyRadarBrandAuditProbeTests(unittest.TestCase):
    def test_python_S_pure_stdlib_for_v47_modules(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import _adv_charts_v47 as v47, advanced_charts as ac, brand_audit as ba, playback_probe as pp; "
            "print(len(ac.ADVANCED_CHART_KINDS), v47.V47_ADV_CHART_KINDS, ba.SCHEMA_VERSION, pp.HOST_CHOICES, pp.CAPTURE_CHOICES)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("10 ('sankey', 'radar') yf-brand-audit/v1", proc.stdout)
        self.assertIn("'wps'", proc.stdout)
        self.assertIn("'ddagrab'", proc.stdout)

    def test_sankey_and_radar_svg_native_pptx_and_validation(self) -> None:
        import advanced_charts as ac
        from motion_kit.palette import CURATED_PALETTES, build_aesthetic_palette

        preset = CURATED_PALETTES["matte-graphite"]
        pal = build_aesthetic_palette(accent_hex=preset["accent"], polarity=preset["polarity"], bg_hex=preset["bg"])
        sankey_spec = {
            "id": "sk-01",
            "type": "sankey",
            "title": "年度算力资金流向",
            "unit": "亿",
            "box": [80, 180, 1120, 620],
            "links": [
                {"source": "集团研发预算", "target": "基座模型训练", "value": 48},
                {"source": "集团研发预算", "target": "推理集群扩容", "value": 32},
                {"source": "集团研发预算", "target": "数据治理", "value": 20},
                {"source": "基座模型训练", "target": "垂类行业落地", "value": 30},
                {"source": "基座模型训练", "target": "开源生态", "value": 18},
                {"source": "推理集群扩容", "target": "垂类行业落地", "value": 24},
                {"source": "推理集群扩容", "target": "边缘端部署", "value": 8},
                {"source": "数据治理", "target": "垂类行业落地", "value": 14},
                {"source": "数据治理", "target": "开源生态", "value": 6},
            ],
        }
        svg_s = ac.render_advanced_chart_svg(sankey_spec, palette=pal)
        root_s = ET.fromstring(svg_s)
        self.assertEqual(root_s.tag.split("}")[-1], "svg")
        self.assertIn("C ", svg_s)
        self.assertIn("基座模型训练", svg_s)

        radar_spec = {
            "id": "rd-01",
            "type": "radar",
            "title": "模型六维基准",
            "unit": "分",
            "max_value": 100,
            "box": [80, 180, 960, 600],
            "axes": ["推理深度", "代码工程", "长文召回", "视觉理解", "响应时延", "成本效率"],
            "series": [
                {"name": "方案 A", "values": [95, 92, 88, 91, 86, 84]},
                {"name": "基线 B", "values": [76, 74, 80, 69, 75, 81]},
            ],
        }
        svg_r = ac.render_advanced_chart_svg(radar_spec, palette=pal)
        root_r = ET.fromstring(svg_r)
        self.assertEqual(root_r.tag.split("}")[-1], "svg")
        self.assertIn("<polygon", svg_r)
        self.assertIn("方案 A", svg_r)

        # 校验环路拦截、负值拦截与超过 3 组雷达系列拦截
        with self.assertRaises(ValueError):
            ac.validate_advanced_chart_spec({
                "id": "bad-cyc",
                "type": "sankey",
                "links": [
                    {"source": "A", "target": "B", "value": 10},
                    {"source": "B", "target": "A", "value": 5},
                ],
            })
        with self.assertRaises(ValueError):
            ac.validate_advanced_chart_spec({
                "id": "bad-radar",
                "type": "radar",
                "axes": ["D1", "D2", "D3", "D4"],
                "series": [
                    {"name": "S1", "values": [1, 2, 3, 4]},
                    {"name": "S2", "values": [1, 2, 3, 4]},
                    {"name": "S3", "values": [1, 2, 3, 4]},
                    {"name": "S4", "values": [1, 2, 3, 4]},
                ],
            })

        # 验证 PPTX 原生 <a:custGeom> 矢量写入与 <a:cubicBezTo> 存在
        prs = Presentation()
        prs.slide_width = Emu(1920 * 6350)
        prs.slide_height = Emu(1080 * 6350)
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        created_s = ac.add_advanced_chart(s1, sankey_spec, 6350.0, 6350.0, palette=pal)
        created_r = ac.add_advanced_chart(s2, radar_spec, 6350.0, 6350.0, palette=pal)
        self.assertGreaterEqual(len(created_s), 15)
        self.assertGreaterEqual(len(created_r), 15)

        xml_s = s1._element.xml
        xml_r = s2._element.xml
        self.assertIn("custGeom", xml_s)
        self.assertIn("cubicBezTo", xml_s)
        self.assertIn("custGeom", xml_r)

    def test_data_to_chart_sankey_and_radar_csv_inference(self) -> None:
        import data_to_chart as dtc

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            sk_csv = td / "flow.csv"
            sk_csv.write_text(
                "来源,去向,金额\n"
                "研发预算,算力训练,48\n"
                "研发预算,推理扩容,32\n"
                "算力训练,行业应用,36\n"
                "推理扩容,行业应用,28\n",
                encoding="utf-8",
            )
            tbl_sk = dtc.parse_tabular_file(sk_csv)
            out_sk = dtc.table_to_chart_spec(tbl_sk, chart_id="sk-csv", kind="auto", unit="亿")
            self.assertEqual(out_sk["chart_kind"], "sankey")
            self.assertEqual(out_sk["target_bucket"], "advanced_charts")
            self.assertEqual(len(out_sk["spec"]["links"]), 4)

            rd_csv = td / "eval.csv"
            rd_csv.write_text(
                "能力维度,新版本,旧版本\n"
                "推理深度,94,76\n"
                "代码工程,92,74\n"
                "视觉理解,90,68\n"
                "响应时延,86,75\n"
                "成本效率,84,81\n",
                encoding="utf-8",
            )
            tbl_rd = dtc.parse_tabular_file(rd_csv)
            out_rd = dtc.table_to_chart_spec(tbl_rd, chart_id="rd-csv", kind="auto", unit="分")
            self.assertEqual(out_rd["chart_kind"], "radar")
            self.assertEqual(out_rd["spec"]["axes"], ["推理深度", "代码工程", "视觉理解", "响应时延", "成本效率"])
            self.assertEqual(len(out_rd["spec"]["series"]), 2)

    def test_brand_audit_compliant_violations_xxe_and_build_cli(self) -> None:
        import brand_audit as ba
        import build

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            spec = {
                "brand_name": "Acme Corp",
                "allowed_fonts": ["Noto Sans SC", "Inter"],
                "brand_colors": ["#141414", "#F5F5F7", "#002FA7"],
                "max_delta_e": 12.0,
                "safe_margin_px": {"left": 60, "right": 60, "top": 40, "bottom": 40},
                "logo_zones": [[1660, 24, 220, 80]],
                "min_body_pt": 14.0,
            }
            spec_p = td / "brand-spec.json"
            spec_p.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")

            # 1) 合规稿：全绿 100 分
            ok_pptx = td / "ok.pptx"
            prs_ok = Presentation()
            prs_ok.slide_width = Emu(1920 * 6350)
            prs_ok.slide_height = Emu(1080 * 6350)
            sl = prs_ok.slides.add_slide(prs_ok.slide_layouts[6])
            tb = sl.shapes.add_textbox(Emu(100 * 6350), Emu(120 * 6350), Emu(900 * 6350), Emu(180 * 6350))
            p = tb.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = "企业合规标题正文"
            r.font.name = "Noto Sans SC"
            r.font.size = Pt(24)
            r.font.color.rgb = RGBColor(0x00, 0x2F, 0xA7)
            # 品牌 LOGO 自身放置在 logo_zone 不应误报
            logo_shp = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(1680 * 6350), Emu(32 * 6350), Emu(180 * 6350), Emu(60 * 6350))
            logo_shp.name = "Brand-Logo-TopRight"
            logo_shp.fill.solid()
            logo_shp.fill.fore_color.rgb = RGBColor(0x00, 0x2F, 0xA7)
            prs_ok.save(str(ok_pptx))

            rep_ok = ba.audit_pptx_brand(ok_pptx, spec_p)
            self.assertTrue(rep_ok["ok"], rep_ok)
            self.assertEqual(rep_ok["score"], 100)
            self.assertEqual(rep_ok["violations"], [])

            # 2) 违规稿：同时触发未授权字体、非品牌荧光色、小字号、禁区侵占与安全边距越界
            bad_pptx = td / "bad.pptx"
            prs_bad = Presentation()
            prs_bad.slide_width = Emu(1920 * 6350)
            prs_bad.slide_height = Emu(1080 * 6350)
            sl_b = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
            tb_b = sl_b.shapes.add_textbox(Emu(10 * 6350), Emu(30 * 6350), Emu(1850 * 6350), Emu(100 * 6350))
            tb_b.name = "Hero-Copy"
            rb = tb_b.text_frame.paragraphs[0].add_run()
            rb.text = "越界测试文字"
            rb.font.name = "Comic Sans MS"
            rb.font.size = Pt(10)
            rb.font.color.rgb = RGBColor(0xFF, 0x00, 0xE6)
            prs_bad.save(str(bad_pptx))

            rep_bad = ba.audit_pptx_brand(bad_pptx, spec_p)
            self.assertFalse(rep_bad["passed"])
            self.assertLess(rep_bad["score"], 70)
            rules_hit = {v["rule"] for v in rep_bad["violations"]}
            self.assertTrue(
                {"unauthorized_font", "off_brand_color", "logo_zone_intrusion", "safe_margin_overflow", "font_size_below_min"}.issubset(rules_hit),
                rules_hit,
            )

            # 3) XXE 恶意 PPTX 必须拦截
            xxe_pptx = td / "xxe.pptx"
            with zipfile.ZipFile(xxe_pptx, "w") as zf:
                zf.writestr(
                    "ppt/presentation.xml",
                    '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><p:presentation/>',
                )
            with self.assertRaises(ValueError):
                ba.audit_pptx_brand(xxe_pptx, spec_p)

            # 4) 验证 build.py brand-audit CLI 子命令与 init-spec
            tpl_spec = ba.build_brand_spec_from_palette("matte-graphite")
            self.assertIn("#141414", tpl_spec["brand_colors"])
            out_rep = td / "audit-out.json"
            build.main(["brand-audit", str(ok_pptx), "--brand-spec", str(spec_p), "--out", str(out_rep), "--strict"])
            self.assertTrue(out_rep.is_file())
            saved = json.loads(out_rep.read_text(encoding="utf-8"))
            self.assertEqual(saved["score"], 100)

    def test_playback_probe_wps_and_ddagrab_60fps_script_and_fallback(self) -> None:
        import playback_probe as pp

        ps_wps_dda = pp._build_windows_probe_script(
            pptx_path=Path("demo.pptx"),
            out_mp4=Path("out.mp4"),
            ffmpeg_bin="ffmpeg.exe",
            step_interval_sec=1.2,
            fps=60,
            max_slides=4,
            host="wps",
            capture="ddagrab",
        )
        self.assertIn("KWPP.Application", ps_wps_dda)
        self.assertIn("'wpp'", ps_wps_dda)
        self.assertIn("ddagrab=framerate=", ps_wps_dda)
        self.assertIn("$fps = 60", ps_wps_dda)
        self.assertIn("$null = $ffProc.Handle", ps_wps_dda)

        # 顺带验证 linear-kinetic-hero 传入外部 image 路径不抛 TypeError
        import scene_recipes as sr

        html_out, meta_entry = sr.render_recipe_slide(
            "linear-kinetic-hero",
            {"title": "外图回归测试", "image": "assets/demo.png", "atmosphere": "matte-graphite"},
            page=1,
            total=2,
            deck_meta={"title": "Demo"},
        )
        self.assertIn("assets/demo.png", html_out)
        self.assertEqual(meta_entry["title"], "外图回归测试")

        with patch("playback_probe.detect_ffmpeg_ddagrab", return_value=True):
            self.assertEqual(pp._resolve_capture_candidates("auto", "ffmpeg.exe", 60), ["ddagrab", "gdigrab"])
            self.assertEqual(pp._resolve_capture_candidates("auto", "ffmpeg.exe", 30), ["gdigrab"])
            self.assertEqual(pp._resolve_capture_candidates("ddagrab", "ffmpeg.exe", 60), ["ddagrab", "gdigrab"])
        with patch("playback_probe.detect_ffmpeg_ddagrab", return_value=False):
            self.assertEqual(pp._resolve_capture_candidates("ddagrab", "ffmpeg.exe", 60), ["gdigrab"])

    def test_version_and_entry_budget_v470(self) -> None:
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        skill_bytes = (REPO / "SKILL.md").read_bytes()
        first_draft_bytes = (REPO / "references" / "first-draft.md").read_bytes()
        self.assertIn(f'version: "{pkg["version"]}"', skill_bytes.decode("utf-8"))
        self.assertNotIn(b"\r\n", skill_bytes)
        self.assertNotIn(b"\r\n", first_draft_bytes)
        self.assertLessEqual(len(skill_bytes) + len(first_draft_bytes), 5800)


if __name__ == "__main__":
    unittest.main()
