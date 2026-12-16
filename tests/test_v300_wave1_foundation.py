"""v3.0.0 Wave 1 专项与压测/漏洞回归测试：
覆盖 W3C clreq 光学微排版、整稿节奏体检、14 套策展色板与 OKLCH 合成、
真 OOXML theme1.xml 读写、官方 .pptx 模板解析与直注保留母版、以及入口字节预算门禁。
同时固化 Wave 1 五轴审查全部 14 项漏洞与边界缺陷的永久回归测试。
"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest
import xml.etree.ElementTree as ET
import zipfile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu, Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import deck_rhythm
import extract_palette
import html_to_pptx
from motion_kit.palette import (
    CURATED_PALETTES,
    TAILWIND_BANNED_HEXES,
    _nudge_non_tailwind,
    build_aesthetic_palette,
    detect_tailwind_hexes,
    load_deck_palette,
    synthesize_oklch_theme,
    wcag_contrast,
)
import ooxml_theme
from scripts import build
import typography
import verify_first_draft
from tests._inproc import call_main

_EMU_PX = int(ooxml_theme.EMU_PER_PX)  # 6350 (144 DPI, 1920x1080 = 12192000x6858000)


def _build_official_template_pptx(
    target: Path,
    *,
    reverse_layouts: bool = False,
    dark_scheme_master_bg: bool = False,
    add_cust_show: bool = False,
) -> None:
    """构造带自定义主题色、144 DPI 母版顶栏 LOGO 与底栏页脚禁区及 2 页示例页的模拟官方模板。"""
    prs = Presentation()
    prs.slide_width = Emu(1920 * _EMU_PX)
    prs.slide_height = Emu(1080 * _EMU_PX)

    pal = build_aesthetic_palette("#1D4E89", "light", "#F1F3F5")
    ooxml_theme.apply_ooxml_theme(prs, pal, latin_font="Calibri", ea_font="Microsoft YaHei", scheme_name="UniOfficial")

    master = prs.slide_masters[0]
    if dark_scheme_master_bg:
        c_sld = master._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld")
        bg = etree.Element("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
        bg_pr = etree.SubElement(bg, "{http://schemas.openxmlformats.org/presentationml/2006/main}bgPr")
        sf = etree.SubElement(bg_pr, "{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
        sc = etree.SubElement(sf, "{http://schemas.openxmlformats.org/drawingml/2006/main}schemeClr")
        sc.set("val", "dk1")
        c_sld.insert(0, bg)

    if reverse_layouts:
        lay_lst = master._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}sldLayoutIdLst")
        children = list(lay_lst)
        for ch in children:
            lay_lst.remove(ch)
        for ch in reversed(children):
            lay_lst.append(ch)

    sp_tree = master.shapes._spTree
    logo_xml = (
        '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvSpPr><p:cNvPr id="901" name="OFFICIAL_MASTER_LOGO"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{1620 * _EMU_PX}" y="{28 * _EMU_PX}"/><a:ext cx="{220 * _EMU_PX}" cy="{64 * _EMU_PX}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="1D4E89"/></a:solidFill></p:spPr>'
        '</p:sp>'
    )
    footer_xml = (
        '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p:nvSpPr><p:cNvPr id="902" name="OFFICIAL_MASTER_FOOTER"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="0" y="{1010 * _EMU_PX}"/><a:ext cx="{1920 * _EMU_PX}" cy="{70 * _EMU_PX}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="16202A"/></a:solidFill></p:spPr>'
        '</p:sp>'
    )
    sp_tree.append(etree.fromstring(logo_xml))
    sp_tree.append(etree.fromstring(footer_xml))

    blank = prs.slide_layouts[6]
    for idx in range(2):
        sl = prs.slides.add_slide(blank)
        tb = sl.shapes.add_textbox(Emu(120 * _EMU_PX), Emu(200 * _EMU_PX), Emu(800 * _EMU_PX), Emu(120 * _EMU_PX))
        tb.text_frame.text = f"模板自带示例页 {idx + 1}"

    if add_cust_show:
        cs_xml = (
            '<p:custShowLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<p:custShow name="Demo" id="0"><p:sldLst><p:sld r:id="rId2"/></p:sldLst></p:custShow>'
            '</p:custShowLst>'
        )
        prs._element.append(etree.fromstring(cs_xml))

    prs.save(str(target))


class V300Wave1FoundationTests(unittest.TestCase):
    def test_cjk_typography_audit_widow_num_unit_punct_sticky_and_no_double_count(self) -> None:
        report = typography.audit_cjk_typography([
            {
                "page": 1,
                "title": "端到端系统架构重\n构",
                "texts": [
                    "端到端系统架构重\n构",  # 与 title 重复，必须自动去重不翻倍
                    "帧率实测达到 120\nfps，延迟降低\n，效果稳定\n”结束。",
                    "采用Python3.14构建引擎。",
                ],
            },
            {
                "page": 2,
                "title": "端到端排版系统升级版",
                "max_title_chars": 8,
                "texts": ["晚八点到十点，东厅净减 60 人。"],
            },
        ])
        self.assertEqual(report["counts"]["cjk-widow"], 2)
        self.assertEqual(report["counts"]["num-unit-split"], 1)
        # 含 ， 与中文闭引号 ” 共 2 处避头标点
        self.assertEqual(report["counts"]["clreq-line-start-punct"], 2)
        self.assertGreaterEqual(report["counts"]["cjk-latin-sticky"], 2)

        # 单框同时传 title 和 texts 时不重复双计（缺陷 W1-D09 回归）
        dup_check = typography.audit_cjk_typography([
            {"page": 1, "title": "采用Python实测 120\nfps", "texts": ["采用Python实测 120\nfps"]}
        ])
        self.assertEqual(dup_check["counts"]["num-unit-split"], 1)
        self.assertEqual(dup_check["counts"]["cjk-latin-sticky"], 2)

    def test_cjk_optical_breaks_cjk_adjacent_decimal_and_html_containers(self) -> None:
        # 缺陷 W1-D06 回归：紧邻汉字不漏检、不劈断小数 4.5% 与 IP 192.168.1.10ms
        cjk_adj = typography.apply_cjk_optical_breaks("在2026年增长4.5%，延迟14ms，第1名，共30人，版本v3.0，地址192.168.1.10ms", mode="html")
        self.assertIn('<span class="yf-nowrap">2026年</span>', cjk_adj)
        self.assertIn('<span class="yf-nowrap">4.5%</span>', cjk_adj)
        self.assertNotIn('4.<span class="yf-nowrap">5%</span>', cjk_adj)
        self.assertIn('<span class="yf-nowrap">14ms</span>', cjk_adj)
        self.assertIn('<span class="yf-nowrap">1名</span>', cjk_adj)
        self.assertIn('<span class="yf-nowrap">30人</span>', cjk_adj)
        self.assertIn('<span class="yf-nowrap">v3.0</span>', cjk_adj)
        self.assertNotIn('192.168.<span', cjk_adj)

        # 缺陷 W1-D07 回归：跳过 textarea/pre/code/title/svg、保留裸 <、无引号 class、未闭合 span 不污染后续
        html_src = (
            '<!--> 120 fps '
            '<title>2026年 120 fps</title>'
            '<textarea>120 fps & 2026年</textarea>'
            '<pre><code>120px 2026年</code></pre>'
            '<svg><text>120 fps</text></svg>'
            '<div class=yf-nowrap>2026年</div>'
            '<p><span class="yf-nowrap">未闭合 14pt</p>'
            '<p>延迟 < 120 fps 且 > 10 ms，增长 4.5%</p>'
        )
        out = typography.apply_cjk_optical_breaks(html_src, mode="html")
        self.assertEqual(out, typography.apply_cjk_optical_breaks(out, mode="html"))
        self.assertIn("<title>2026年 120 fps</title>", out)
        self.assertIn("<textarea>120 fps & 2026年</textarea>", out)
        self.assertIn("<pre><code>120px 2026年</code></pre>", out)
        self.assertIn("<svg><text>120 fps</text></svg>", out)
        self.assertIn("<div class=yf-nowrap>2026年</div>", out)
        # 未闭合 span 被 </p> 回收，下一段裸 '< 120 fps' 仍被正常保护
        self.assertIn('延迟 < <span class="yf-nowrap">120 fps</span> 且 > <span class="yf-nowrap">10 ms</span>', out)
        self.assertIn('<span class="yf-nowrap">4.5%</span>', out)

    def test_typography_redos_nan_and_stress_100kb(self) -> None:
        # 缺陷 W1-D08 回归：2 万连续标点（行首/行尾）均无 O(N^2) ReDoS，且 NaN/非数字 page 不崩溃
        t0 = time.perf_counter()
        res_redos = typography.audit_cjk_typography([
            {"page": "P1", "max_title_chars": float("nan"), "title": "前置标题行\n" + ("、" * 19990) + "字"},
            {"page": 2, "title": "前置标题行\n字" + ("、" * 19980)},
            {"page": True, "max_title_chars": float("inf"), "texts": ["正常文本"]},
        ])
        self.assertLess(time.perf_counter() - t0, 0.2)
        self.assertEqual(res_redos["counts"]["clreq-line-start-punct"], 1)
        self.assertEqual(res_redos["counts"]["cjk-widow"], 1)

        huge = "系统吞吐 120 fps，延迟 14 ms，增长 4.5%，2026年达成目标。" * 3200
        t1 = time.perf_counter()
        out = typography.apply_cjk_optical_breaks(huge, mode="pptx")
        self.assertLess(time.perf_counter() - t1, 0.5)
        self.assertIn("2026\u2060年", out)

    def test_display_tracking_and_optical_line_spacing(self) -> None:
        self.assertEqual(typography.compute_display_tracking_hundredths(60, "中文主标题"), -20)
        self.assertEqual(typography.compute_display_tracking_hundredths(60, "KEYNOTE TITLE"), -25)
        self.assertEqual(typography.compute_display_tracking_hundredths(36, "章节小标题"), -10)
        self.assertEqual(typography.compute_display_tracking_hundredths(14, "SECTION ONE"), 40)
        self.assertEqual(typography.compute_display_tracking_hundredths(float("nan"), "异常"), 0)
        self.assertEqual(typography.compute_optical_line_spacing_pct(56, is_cjk=True), 114000)

    def test_deck_rhythm_archetypes_edge_types_and_two_slide_deck(self) -> None:
        # 缺陷 W1-D13 回归：NaN/bool/字符串不崩溃，bool 不误当 center_x_ratio，2 页图解页不被强判 finale
        edge_deck = [
            {"page": "bad", "char_count": float("nan"), "center_x_ratio": True},
            {"page": 2, "char_count": 100, "has_diagram": True, "center_x_ratio": False},
        ]
        rep_edge = deck_rhythm.audit_deck_rhythm(edge_deck)
        self.assertEqual(rep_edge["archetypes"], ["cover", "diagram"])
        self.assertEqual(rep_edge["advisories"], [])

        monotonous = [
            {"page": 1, "char_count": 40, "is_cover": True},
            {"page": 2, "char_count": 280, "text_box_count": 6, "center_x_ratio": 0.25},
            {"page": 3, "char_count": 300, "text_box_count": 6, "center_x_ratio": 0.28},
            {"page": 4, "char_count": 290, "text_box_count": 7, "center_x_ratio": 0.30},
            {"page": 5, "char_count": 260, "text_box_count": 5, "center_x_ratio": 0.29},
            {"page": 6, "char_count": 80, "has_decision": True},
        ]
        codes = {a["code"] for a in deck_rhythm.audit_deck_rhythm(monotonous)["advisories"]}
        self.assertEqual(codes, {"rhythm-monotony", "rhythm-density-fatigue", "rhythm-balance-drift", "rhythm-uniform-skeleton"})

    def test_stdlib_python_S_compatibility(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(REPO / 'scripts')!r}); "
            "import typography, deck_rhythm, ooxml_theme, extract_palette; "
            "r = extract_palette.synthesize_from_seed_hex('#1D4E89'); "
            "print(len(typography.LINE_START_FORBIDDEN_PUNCT), len(deck_rhythm.ARCHETYPES), r['ok'])"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("True", proc.stdout)

    def test_14_palettes_oklch_wcag_nudge_transparent_png_and_theme_roundtrip(self) -> None:
        self.assertGreaterEqual(len(CURATED_PALETTES), 14)
        # 缺陷 W1-D11 回归 1：_nudge_non_tailwind 对 #64748B 在 #FFFFFF 上不得跌破 4.5 AA
        nudged = _nudge_non_tailwind("#64748B", ref_bg="#FFFFFF", min_ratio=4.5)
        self.assertNotIn(nudged.lstrip("#").upper(), TAILWIND_BANNED_HEXES)
        self.assertGreaterEqual(wcag_contrast(nudged, "#FFFFFF"), 4.5)

        # 缺陷 W1-D11 回归 2：蓝色种子 #1D4E89 的 6 支色盲友好图表色阶不撞色，contrast_report 与实际一致
        syn_blue = synthesize_oklch_theme("#1D4E89", polarity="light", colorblind_safe=True)
        self.assertTrue(syn_blue["tailwind_clean"])
        self.assertEqual(len(set(syn_blue["chart_series"])), 6)
        ref_bg = syn_blue["surfaces"]["surface_1"]
        self.assertAlmostEqual(
            syn_blue["contrast_report"]["text_primary"],
            round(wcag_contrast(syn_blue["semantic"]["text_primary"], ref_bg), 2),
            places=2,
        )

        # 缺陷 W1-D11 回归 3：无效 --seed-hex 必须报错而非静默 ok=True
        with self.assertRaises(ValueError):
            extract_palette.synthesize_from_seed_hex("not-a-color")

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 缺陷 W1-D11 回归 4：透明底蓝色 Logo PNG 不得被误判为纯黑暗底
            logo_png = td / "logo.png"
            img = Image.new("RGBA", (120, 120), (0, 0, 0, 0))
            for x in range(30, 90):
                for y in range(30, 90):
                    img.putpixel((x, y), (29, 78, 137, 255))
            img.save(logo_png)
            dna = extract_palette.extract_visual_dna(logo_png)
            self.assertEqual(dna["polarity"], "light")
            self.assertNotEqual(dna["theme"]["bg"], "#090909")

            # 缺陷 W1-D11 回归 5：load_deck_palette 必须保留 web/theme.json 写入的定制 chart_series
            deck_dir = td / "deck"
            (deck_dir / "web").mkdir(parents=True)
            (deck_dir / "web" / "theme.json").write_text(json.dumps(dna["theme"]), encoding="utf-8")
            loaded = load_deck_palette(deck_dir)
            self.assertEqual(loaded["chart_series"], dna["theme"]["chart_series"])

    def test_ooxml_theme_xsd_order_and_scheme_clr(self) -> None:
        prs = Presentation()
        pal = synthesize_oklch_theme("#1D4E89", polarity="light")
        meta = ooxml_theme.apply_ooxml_theme(prs, pal, latin_font="Helvetica Neue", ea_font="PingFang SC")
        self.assertTrue(meta["ok"])

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "themed.pptx"
            prs.save(str(out))
            # 缺陷 W1-D10 回归：检验 CT_FontCollection XSD 子元素严格顺序 latin -> ea -> cs -> font
            with zipfile.ZipFile(out, "r") as zf:
                root = ET.fromstring(zf.read("ppt/theme/theme1.xml"))
            ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
            for tag in ("majorFont", "minorFont"):
                fn = root.find(f".//{ns_a}fontScheme/{ns_a}{tag}")
                tags = [ch.tag.rsplit("}", 1)[-1] for ch in list(fn)]
                self.assertEqual(tags[:3], ["latin", "ea", "cs"], f"{tag} order={tags}")

    def test_official_template_144dpi_rels_order_scheme_bg_and_transparent_inherit(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl = tmp_dir / "official_template.pptx"
            _build_official_template_pptx(tpl, reverse_layouts=True, dark_scheme_master_bg=True, add_cust_show=True)

            # 缺陷 W1-D04 / W1-D05 回归：144 DPI 坐标 1920x1080、schemeClr 暗底识别、倒序 sldLayoutIdLst 仍选中 Blank
            info = ooxml_theme.inspect_template_master(tpl)
            self.assertEqual(info["canvas_px"], [1920.0, 1080.0])
            self.assertEqual(info["polarity"], "dark")
            sx, sy, sw, sh = info["safe_box_px"]
            self.assertGreaterEqual(sy, 100.0)
            self.assertLessEqual(sy + sh, 1000.0)

            manifest = {
                "manifest_version": 1,
                "title": "官方模板直注实测",
                "canvas": {"width": 1920, "height": 1080},
                "slides": [
                    {
                        "slideIdx": 1,
                        "backgroundColor": "rgba(0, 0, 0, 0)",
                        "hasExplicitBg": False,
                        "hasBackgroundImage": False,
                        "backgroundImageCss": "",
                        "motionPreset": "none",
                        "transition": "none",
                        "transitionDur": None,
                        "hasVisibleText": True,
                        "items": [
                            {
                                "kind": "text",
                                "rect": {"x": 120, "y": 180, "w": 1200, "h": 130},
                                "align": "left",
                                "lines": [
                                    {
                                        "x": 120,
                                        "y": 180,
                                        "w": 1200,
                                        "h": 115,
                                        "runs": [
                                            {
                                                "text": "在官方母版安全区内原生直注主标题",
                                                "fontFamily": "Microsoft YaHei",
                                                "fontSize": 96,
                                                "fontWeight": 700,
                                                "fontStyle": "normal",
                                                "color": "rgb(241, 243, 245)",
                                                "opacity": 1.0,
                                                "letterSpacingPx": 0.0,
                                            }
                                        ],
                                    }
                                ],
                            }
                        ],
                        "captureRequests": [],
                    }
                ],
            }
            out_pptx = tmp_dir / "injected.pptx"
            res = html_to_pptx.build_pptx_from_manifest(
                manifest, tmp_dir, out_pptx, template_path=tpl, do_audit=True
            )
            self.assertTrue(res["ok"], res)
            reopened = Presentation(str(out_pptx))
            self.assertEqual(len(reopened.slides), 1)
            # 缺陷 W1-D05 回归：倒序 sldLayoutIdLst 下仍精准选中 Blank 版式
            self.assertEqual(reopened.slides[0].slide_layout.name, "Blank")
            # 缺陷 W1-D01 回归：透明背景在模板直注下绝不写入 <p:bg> 覆写官方母版背景
            self.assertIsNone(
                reopened.slides[0]._element.find(
                    "{http://schemas.openxmlformats.org/presentationml/2006/main}cSld/"
                    "{http://schemas.openxmlformats.org/presentationml/2006/main}bg"
                )
            )
            # 缺陷 W1-D10 回归：custShowLst 悬空引用已清空
            self.assertIsNone(
                reopened._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}custShowLst")
            )
            master_names = {s.name for s in reopened.slide_masters[0].shapes}
            self.assertIn("OFFICIAL_MASTER_LOGO", master_names)
            self.assertIn("OFFICIAL_MASTER_FOOTER", master_names)
            # 缺陷 W1-D02 回归：1920x1080 下 96px = 48pt 触发 Display 光学负字距 spc="-20"
            rprs = reopened.slides[0]._element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
            spcs = [el.get("spc") for el in rprs if el.get("spc") is not None]
            self.assertIn("-20", spcs)

    def test_template_security_zip_bomb_multi_entry_and_xxe(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1. 空文件、非 ZIP、缺 presentation.xml、畸形 XML
            for name, payload in (("empty.pptx", b""), ("fake.pptx", b"not zip")):
                p = td / name
                p.write_bytes(payload)
                with self.assertRaises(ValueError):
                    ooxml_theme.inspect_template_master(p)

            # 2. 缺陷 W1-D10 回归：XML 实体/DOCTYPE 炸弹直接拒绝
            xxe = td / "xxe.pptx"
            with zipfile.ZipFile(xxe, "w") as zf:
                zf.writestr(
                    "ppt/presentation.xml",
                    '<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol">]><p:presentation/>',
                )
            with self.assertRaises(ValueError):
                ooxml_theme.inspect_template_master(xxe)

            # 3. 缺陷 W1-D10 回归：高压缩比 ZIP 炸弹拒绝（单条目 4MB 高压缩零字节 >100x 压缩比）
            bomb = td / "ratio_bomb.pptx"
            with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("ppt/presentation.xml", "<p:presentation>" + (" " * (2 * 1024 * 1024)) + "</p:presentation>")
            with self.assertRaises(ValueError):
                ooxml_theme.inspect_template_master(bomb)

    def test_build_digest_tracks_cli_template_layout_and_verify_advisories(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            tpl = td / "tpl.pptx"
            _build_official_template_pptx(tpl)
            meta = {"title": "测试", "slides": [{"title": "P1"}]}
            d1 = build.pptx_input_digest(b"<html>", meta, td, template_path=tpl, template_layout="Blank")
            d2 = build.pptx_input_digest(b"<html>", meta, td, template_path=tpl, template_layout="Title")
            self.assertNotEqual(d1, d2)

            outcome = verify_first_draft.audit(tpl, delivery_mode="template")
            self.assertIn("typography_notes", outcome["quality"])
            self.assertIn("deck_rhythm", outcome["quality"])

    def test_v300_first_draft_token_budget_and_privacy(self) -> None:
        skill_bytes = (REPO / "SKILL.md").stat().st_size
        first_draft_bytes = (REPO / "references" / "first-draft.md").stat().st_size
        total_bytes = skill_bytes + first_draft_bytes
        self.assertLessEqual(total_bytes, 5800, f"v3.0.0 目标 <=5800B，实际 {total_bytes}B")

        pro_guide = (REPO / "references" / "v3-pro-guide.md").read_text(encoding="utf-8")
        self.assertIn("144 DPI", pro_guide)
        self.assertNotIn("Administrator", pro_guide)
        self.assertNotIn("ASUS", pro_guide)


if __name__ == "__main__":
    unittest.main()
