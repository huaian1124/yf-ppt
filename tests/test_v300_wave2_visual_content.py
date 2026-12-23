"""v3.0.0 Wave 2 专项与压力/漏洞回归测试：
覆盖杂志级构图（Quiet-Zone / 缓动渐晕 / 6 种矢量裁切）、4 类高阶出版图表与终点直标防碰撞、
10 类原生可编辑结构图解（含 6 类新增与溢出检查）、纯标准库 OMML 数学公式、原生多 Run 语法高亮代码块、
以及 build.py 离线网页双端槽位注入与 Wave 2 五轴审查全部 18 项缺陷的永久回归验证。
"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET

from PIL import Image
from pptx import Presentation
from pptx.util import Emu

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import advanced_charts
import html_to_pptx
import native_diagrams
import native_math_code
from scripts import build
import verify_first_draft
import visual_framing
from motion_kit.palette import synthesize_oklch_theme
from tests._inproc import call_main

_PX = 6350.0  # 144 DPI


def _new_slide():
    prs = Presentation()
    prs.slide_width = Emu(round(1920 * _PX))
    prs.slide_height = Emu(round(1080 * _PX))
    return prs, prs.slides.add_slide(prs.slide_layouts[6])


class V300Wave2VisualContentTests(unittest.TestCase):
    def test_visual_framing_quiet_zone_scrim_direction_ecmasppr_and_crops(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 左半纯静谧深灰、右半高频棋盘噪点 -> 推荐 left 口袋，scrim_css 必须为 "to left" 压暗左侧文字区（W2-C9）
            img_path = td / "hero.png"
            img = Image.new("RGB", (240, 120), (32, 34, 38))
            for x in range(130, 240):
                for y in range(120):
                    v = 240 if ((x + y) % 2 == 0) else 20
                    img.putpixel((x, y), (v, v, v))
            img.save(img_path)

            qz = visual_framing.detect_quiet_zone(img_path)
            self.assertEqual(qz["recommended_pocket"], "left")
            self.assertIn("linear-gradient(to left,", qz["scrim_css"])
            self.assertEqual(qz["layout_class"], ".layout-pocket")

            # 上半静谧、下半高噪点 -> 不应推荐文字在底部的 .layout-focus-top（W2-C9）
            top_quiet = td / "top_quiet.png"
            img2 = Image.new("RGB", (240, 120), (240, 238, 234))
            for x in range(240):
                for y in range(60, 120):
                    v = 240 if ((x + y) % 2 == 0) else 15
                    img2.putpixel((x, y), (v, v, v))
            img2.save(top_quiet)
            qz_top = visual_framing.detect_quiet_zone(top_quiet)
            self.assertEqual(qz_top["recommended_pocket"], "top")
            self.assertIn("linear-gradient(to top,", qz_top["scrim_css"])
            self.assertNotEqual(qz_top["layout_class"], ".layout-focus-top")

            # 1x1 透明图不崩，坏图抛 ValueError
            tiny = td / "tiny.png"
            Image.new("RGBA", (1, 1), (0, 0, 0, 0)).save(tiny)
            self.assertEqual(visual_framing.detect_quiet_zone(tiny)["suggested_ink"], "#181615")

            # add_eased_scrim_shape ECMA-376 spPr 顺序（gradFill 必须在 ln 之前）+ 拒绝 NaN（W2-C8 / W2-R2）
            prs, slide = _new_slide()
            scrim = visual_framing.add_eased_scrim_shape(slide, 0, 0, 760, 1080, _PX, _PX, direction="left")
            sp_tags = [ch.tag.rsplit("}", 1)[-1] for ch in list(scrim._element.spPr)]
            self.assertIn("gradFill", sp_tags)
            self.assertIn("ln", sp_tags)
            self.assertLess(sp_tags.index("gradFill"), sp_tags.index("ln"), sp_tags)
            with self.assertRaises(ValueError):
                visual_framing.add_eased_scrim_shape(slide, float("nan"), 0, 200, 200, _PX, _PX)

            for mask_kind in visual_framing.CROP_MASK_KINDS:
                pic = slide.shapes.add_picture(str(img_path), Emu(100000), Emu(100000), Emu(2000000), Emu(1200000))
                self.assertEqual(visual_framing.apply_native_image_crop_shape(pic, mask_kind), mask_kind)
                tags = [ch.tag.rsplit("}", 1)[-1] for ch in list(pic._element.spPr)]
                geom_idx = next(i for i, t in enumerate(tags) if t in ("prstGeom", "custGeom"))
                self.assertEqual(geom_idx, tags.index("xfrm") + 1, tags)

    def test_advanced_charts_xss_escape_no_overlap_and_strict_validation(self) -> None:
        # 缺陷 W2-C2 / W2-R1 回归：unit 含 <script> 与控制符 \x01 均安全转义且无可执行 script 节点
        pal = synthesize_oklch_theme("#1D4E89", polarity="light")
        xss_slope = {
            "id": "s_xss", "type": "slope", "title": "安全\x01测试", "unit": "<script>alert(1)</script>",
            "box": [80, 140, 860, 480], "periods": ["2024", "2026"],
            "series": [{"name": "A", "start": 10, "end": 20, "highlight": True}],
        }
        svg_s = advanced_charts.render_advanced_chart_svg(xss_slope, palette=pal)
        root_s = ET.fromstring(svg_s)
        self.assertEqual(root_s.findall(".//{http://www.w3.org/2000/svg}script"), [])

        xss_dumb = {
            "id": "d_xss", "type": "dumbbell", "unit": "<script>alert(1)</script>",
            "box": [80, 140, 860, 480],
            "items": [{"label": "项1", "start": 10, "end": 30, "highlight": True}],
        }
        root_d = ET.fromstring(advanced_charts.render_advanced_chart_svg(xss_dumb, palette=pal))
        self.assertEqual(root_d.findall(".//{http://www.w3.org/2000/svg}script"), [])

        # 缺陷 W2-R2 回归：拒绝 NaN / bool / 非法数值
        with self.assertRaises(ValueError):
            advanced_charts.validate_advanced_chart_spec({
                "id": "bad", "type": "slope", "series": [{"name": "A", "start": float("nan"), "end": 10}]
            })
        with self.assertRaises(ValueError):
            advanced_charts.validate_advanced_chart_spec({
                "id": "bad2", "type": "small_multiples", "cols": True,
                "panels": [{"title": "A", "values": [1, 2]}, {"title": "B", "values": [3, 4]}],
            })

        # 缺陷 W2-R2 / W2-O1 回归：small_multiples PPTX 零文本重叠 + waterfall 负柱桥接线 + deck_rhythm 识别 advchart-
        with tempfile.TemporaryDirectory() as tmp:
            out_p = Path(tmp) / "adv.pptx"
            prs, slide = _new_slide()
            sm_spec = {
                "id": "sm1", "type": "small_multiples", "title": "三组同刻度", "unit": "%",
                "box": [80, 120, 800, 420], "cols": 3,
                "panels": [
                    {"title": "计算机学院", "values": [20, 45, 78], "highlight": True},
                    {"title": "电子工程", "values": [30, 34, 48]},
                    {"title": "经管学院", "values": [15, 22, 36]},
                ],
            }
            wf_spec = {
                "id": "wf1", "type": "waterfall", "title": "成本桥", "unit": "万",
                "box": [920, 120, 900, 460],
                "items": [
                    {"label": "期初", "value": 100, "kind": "start"},
                    {"label": "降本", "value": -40, "kind": "delta"},
                    {"label": "增效", "value": 25, "kind": "delta"},
                    {"label": "期末", "kind": "total"},
                ],
            }
            sm_shapes = advanced_charts.add_advanced_chart(slide, sm_spec, _PX, _PX, palette=pal)
            wf_shapes = advanced_charts.add_advanced_chart(slide, wf_spec, _PX, _PX, palette=pal)
            # 确认 waterfall 含虚线桥接连线、small_multiples 含末点圆点
            self.assertTrue(any("bridge-" in s.name for s in wf_shapes))
            self.assertTrue(any("-end" in s.name for s in sm_shapes))
            prs.save(str(out_p))
            rep = verify_first_draft.audit(out_p, delivery_mode="static")
            overlaps = [o for o in rep["quality"]["layout_overlaps"] if o["kind"] == "text-partial-overlap"]
            self.assertEqual(overlaps, [], overlaps)
            self.assertEqual(rep["quality"]["deck_rhythm"]["archetypes"], ["data"])

    def test_10_diagrams_self_closing_slot_highlight_offset_and_str_guard(self) -> None:
        self.assertGreaterEqual(len(native_diagrams.DIAGRAM_KINDS), 10)
        pal = synthesize_oklch_theme("#B84A27", polarity="light")

        # 缺陷 W2-C7 回归：tree/hub_spoke 未传 root/center 时，items 末项 highlight 生效且不偏移
        tree_spec = {
            "id": "t2", "kind": "tree", "highlight": 2, "box": [80, 120, 1100, 520],
            "items": [{"title": "ROOT"}, {"title": "B0"}, {"title": "B1"}],
        }
        tree_svg = native_diagrams.render_diagram_svg(tree_spec, palette=pal)
        ET.fromstring(tree_svg)
        self.assertIn("#" + native_diagrams._resolve_tokens(pal, tree_spec)["accent_tint"], tree_svg)

        hub_spec = {
            "id": "h2", "kind": "hub_spoke", "highlight": 3, "box": [80, 120, 1100, 520],
            "items": [{"title": "HUB"}, {"title": "S1"}, {"title": "S2"}, {"title": "S3"}],
        }
        hub_svg = native_diagrams.render_diagram_svg(hub_spec, palette=pal)
        ET.fromstring(hub_svg)
        self.assertIn("#" + native_diagrams._resolve_tokens(pal, hub_spec)["accent_tint"], hub_svg)

        # 缺陷 W2-R3 回归：modules="Auth" 单字符串不拆成 4 字母卡片
        arch_spec = {
            "id": "a1", "kind": "architecture", "box": [80, 120, 1100, 500],
            "items": [{"label": "安全", "modules": "Auth"}, {"label": "空层", "modules": [], "body": "默认说明"}],
            "pillars": [{"label": "治理", "body": "全链路审计"}],
        }
        arch_svg = native_diagrams.render_diagram_svg(arch_spec, palette=pal)
        ET.fromstring(arch_svg)
        self.assertIn(">Auth<", arch_svg)

        # 缺陷 W2-C6 回归：prepare_diagrams 安全展开自闭合 <div data-yf-native-diagram="d1"/>，不复制标签
        meta = {"slides": [{"diagrams": [tree_spec]}]}
        src = '<section class="slide"><div data-yf-native-diagram="t2"/></section>'
        out_html, found = native_diagrams.prepare_diagrams(src, meta, palette=pal)
        self.assertEqual(found, {"t2"})
        self.assertEqual(out_html.count('data-yf-native-diagram="t2"'), 1)
        self.assertIn("<svg ", out_html)
        self.assertIn("</div></section>", out_html)

    def test_omml_math_matrix_left_nary_verify_and_multilang_code_tokenizer(self) -> None:
        # 缺陷 W2-C3 回归：双矩阵相连不吞噬后续表达式，空矩阵生成合法 <m:mr>
        m_res = native_math_code.latex_to_omml_xml(
            r"\begin{pmatrix} a & b \\ c & d \end{pmatrix} + \begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}"
        )
        self.assertEqual(m_res["unsupported_macros"], [])
        self.assertEqual(m_res["omml_xml"].count("<m:m>"), 2)
        ET.fromstring(m_res["omml_xml"])

        empty_m = native_math_code.latex_to_omml_xml(r"\begin{pmatrix}\end{pmatrix}")
        self.assertIn("<m:mr>", empty_m["omml_xml"])
        ET.fromstring(empty_m["omml_xml"])

        # 缺陷 W2-C4 回归：未闭合 \left 不吞噬外层 \frac 的 '}'
        unclosed_left = native_math_code.latex_to_omml_xml(r"\frac{\left( a}{b}")
        self.assertIn("<m:den><m:r><m:t>b</m:t></m:r></m:den>", unclosed_left["omml_xml"])

        # 缺陷 W2-C5 回归：<m:nary> 绑定后续项进入 <m:e> 且单公式页通过 verify_first_draft
        nary_res = native_math_code.latex_to_omml_xml(r"\sum_{i=1}^{N} x_i + \x01y")
        self.assertNotIn("<m:e/>", nary_res["omml_xml"])
        ET.fromstring(nary_res["omml_xml"])

        with tempfile.TemporaryDirectory() as tmp:
            eq_pptx = Path(tmp) / "math_only.pptx"
            prs, slide = _new_slide()
            native_math_code.add_native_math_block(
                slide, {"id": "eq1", "latex": r"\sum_{i=1}^{N} x_i = \frac{a}{b}", "box": [120, 200, 960, 200]}, _PX, _PX
            )
            prs.save(str(eq_pptx))
            audit = verify_first_draft.audit(eq_pptx, delivery_mode="static")
            self.assertTrue(audit["ok"], audit["errors"])

        # 缺陷 W2-C10 回归：Rust #、Python //、JS --、跨行 Python 三引号与 /*...*/ 均不被误吞
        rust_toks = native_math_code.tokenize_code('#[derive(Debug)] // ok', 'rust')[0]
        self.assertIn(("comment", "// ok"), rust_toks)
        py_toks = native_math_code.tokenize_code('n = a // 2  # half', 'python')[0]
        self.assertIn(("number", "2"), py_toks)
        self.assertIn(("comment", "# half"), py_toks)
        js_toks = native_math_code.tokenize_code('i--; // dec', 'javascript')[0]
        self.assertIn(("comment", "// dec"), js_toks)
        py_multi = native_math_code.tokenize_code('"""a\n# inside_doc\n"""\nx = 1 # real', 'python')
        self.assertEqual(py_multi[1], [("string", "# inside_doc")])
        self.assertIn(("comment", "# real"), py_multi[3])

        # 缺陷 W2-O2 回归：代码块忽略 bool highlight_lines，含标题栏且清阴影
        prs2, slide2 = _new_slide()
        c_shapes = native_math_code.add_native_code_block(
            slide2,
            {"id": "c1", "language": "python", "title": "core.py", "code": "x = 1\ny = 2", "highlight_lines": [True, 2], "box": [100, 160, 800, 280]},
            _PX, _PX,
        )
        self.assertEqual(len(c_shapes), 3)  # bg + title + text

    def test_build_html_preview_injection_for_advchart_math_code_and_ctrl_href_guard(self) -> None:
        # 缺陷 W2-C1 回归：build.py export --html-only 必须向 deck.html 真实注入高阶图表/公式/代码预览
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web" / "index.html").write_text(
                '<!doctype html><html><head></head><body>'
                '<section class="slide" data-slide="1">'
                '<div data-yf-advanced-chart="adv1"></div>'
                '<div data-yf-math="eq1"></div>'
                '<div data-yf-code="c1"/>'
                '</section></body></html>',
                encoding="utf-8",
            )
            meta = {
                "title": "Wave 2 网页注入联调",
                "slides": [
                    {
                        "title": "P1",
                        "advanced_charts": [
                            {"id": "adv1", "type": "slope", "series": [{"name": "核心", "start": 10, "end": 40, "highlight": True}]}
                        ],
                        "math_blocks": [{"id": "eq1", "latex": r"\frac{a}{b}"}],
                        "code_blocks": [{"id": "c1", "language": "python", "code": "def f():\n    return 1"}],
                    }
                ],
            }
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            res = call_main(build.main, ["export", str(deck), "--html-only"])
            self.assertEqual(res.returncode, 0, res.stderr)
            out_html = (deck / "dist" / "deck.html").read_text(encoding="utf-8")
            self.assertIn("<svg ", out_html)
            self.assertIn("yf-math-block", out_html)
            self.assertIn("yf-code-block", out_html)

            # 缺陷 W2-R1 / W2-R4 回归：含控制符 \x01 的超链接不致 prs.save 崩；非法 cropMask 类型被校验拦截
            bad_manifest = {
                "manifest_version": 1, "canvas": {"width": 1920, "height": 1080},
                "slides": [{
                    "slideIdx": 1, "backgroundColor": "rgb(255,255,255)", "hasBackgroundImage": False,
                    "backgroundImageCss": "", "motionPreset": "none", "transition": "none", "transitionDur": None,
                    "hasVisibleText": False,
                    "items": [{"kind": "img", "src": "x.png", "rect": {"x": 10, "y": 10, "w": 100, "h": 100}, "cropMask": 12345}],
                    "captureRequests": [],
                }],
            }
            with self.assertRaises(ValueError):
                html_to_pptx.validate_slide_manifest(bad_manifest)

            ctrl_href_manifest = {
                "manifest_version": 1, "canvas": {"width": 1920, "height": 1080},
                "slides": [{
                    "slideIdx": 1, "backgroundColor": "rgb(255,255,255)", "hasBackgroundImage": False,
                    "backgroundImageCss": "", "motionPreset": "none", "transition": "none", "transitionDur": None,
                    "hasVisibleText": True,
                    "items": [{
                        "kind": "text", "rect": {"x": 100, "y": 100, "w": 600, "h": 80}, "align": "left",
                        "lines": [{
                            "x": 100, "y": 100, "w": 600, "h": 50,
                            "runs": [{
                                "text": "控制符链接测试", "fontFamily": "Microsoft YaHei", "fontSize": 32,
                                "fontWeight": 400, "fontStyle": "normal", "color": "rgb(20,20,20)",
                                "opacity": 1.0, "letterSpacingPx": 0.0, "href": "https://example.com/\x01bad",
                            }],
                        }],
                    }],
                    "captureRequests": [],
                }],
            }
            out_safe = deck / "safe_href.pptx"
            r_safe = html_to_pptx.build_pptx_from_manifest(ctrl_href_manifest, deck, out_safe, do_audit=True)
            self.assertTrue(r_safe["ok"], r_safe)

    def test_wave2_stdlib_python_S_compatibility(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(REPO / 'scripts')!r}); "
            "import visual_framing, advanced_charts, native_diagrams, native_math_code; "
            "r = native_math_code.latex_to_omml_xml(r'\\frac{a}{b}'); "
            "print(len(native_diagrams.DIAGRAM_KINDS), len(advanced_charts.ADVANCED_CHART_KINDS), r['ok'])"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        n_diag, n_adv, ok_flag = proc.stdout.strip().split()
        self.assertGreaterEqual(int(n_diag), 10)
        self.assertGreaterEqual(int(n_adv), 6)
        self.assertEqual(ok_flag, "True")


if __name__ == "__main__":
    unittest.main()
