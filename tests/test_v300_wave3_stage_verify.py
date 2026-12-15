"""v3.0.0 Wave 3 专项与压测/漏洞回归测试：
覆盖：
1. 原生点击步进 <p:timing>（空组/重复步/跨步去重/grpId=0/<p:bldLst> 合法性、motion=none 与双动画防冲突）；
2. deck.html 双屏演讲台与审阅快捷键（Node 实测 JS 零语法错、Ctrl/Meta/Alt 与 select 拦截、BroadcastChannel 稿件隔离与零回环、@media print 隐藏、XSS 隔离）；
3. 结构化讲稿与独立打印讲义（--no-embed 跨目录相对路径、单字符串 sources 防拆字、非 deck_shell 静态 HTML 零污染）；
4. Windows PowerPoint/WPS COM 导图路由（3:4/16:9/4:3 等比不拉伸、auto 顺序回退 WPS、超时仅清新增孤儿 PID、DisplayAlerts/AutomationSecurity 保护）；
5. --only-slides 解析与 defect_crops（严格对齐 text_review bbox_pct 与 verify_deck xyxy bbox/issue_details/contrast_issues，4K/半分辨率缩放与越界回退整页）；
6. 纯标准库 python -S 兼容校验。
"""
from __future__ import annotations

import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET

from PIL import Image
from pptx import Presentation
from pptx.util import Emu

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import com_renderer
import deck_shell
import defect_crops
import handout
import html_to_pptx
from motion_kit.ooxml import append_click_step_effects, append_slide_timing_effects
from scripts import build
import text_review
import verify_deck


class V300Wave3StageVerifyTests(unittest.TestCase):
    def test_click_step_ooxml_timing_dedup_bldlst_and_motion_none_guard(self) -> None:
        prs = Presentation()
        prs.slide_width = Emu(1920 * 6350)
        prs.slide_height = Emu(1080 * 6350)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        s1 = sl.shapes.add_textbox(Emu(100000), Emu(100000), Emu(500000), Emu(200000))
        s2 = sl.shapes.add_textbox(Emu(100000), Emu(400000), Emu(500000), Emu(200000))
        s3 = sl.shapes.add_textbox(Emu(100000), Emu(700000), Emu(500000), Emu(200000))

        append_slide_timing_effects(
            sl,
            [lambda nid: (
                f'<p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                f'<p:cTn id="{nid()}" dur="300" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn></p:par>'
            )],
        )
        # 回归：空组 [0, -2, True] 必须跳过无幻影点击，同 step 合并，跨 step 去重 spid
        added = append_click_step_effects(
            sl,
            [
                (1, [0, -2, True]),
                (2, [s1.shape_id, s2.shape_id]),
                (2, [s2.shape_id, s3.shape_id]),
                (3, [s1.shape_id]),
            ],
        )
        self.assertEqual(added, 3)

        timing = sl._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
        self.assertIsNotNone(timing)
        ids = [
            el.get("id")
            for el in timing.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}cTn")
        ]
        self.assertEqual(len(ids), len(set(ids)), f"发现重复 cTn id：{ids}")
        xml_str = ET.tostring(timing, encoding="unicode")
        self.assertEqual(xml_str.count('nodeType="clickEffect"'), 1)
        self.assertIn('grpId="0"', xml_str)
        self.assertNotIn('grpId="1"', xml_str)
        # 验证 <p:bldLst> 存在且严格排在 <p:tnLst> 之后
        child_tags = [c.tag.rsplit("}", 1)[-1] for c in timing]
        self.assertEqual(child_tags[:2], ["tnLst", "bldLst"])
        self.assertIn(f'spid="{s1.shape_id}"', xml_str)
        self.assertIn(f'spid="{s3.shape_id}"', xml_str)

        # manifest 编译：motionPreset="none" 严禁注入点击步进；双写 clickStep+anim 不得重复绑定自动入场
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)

            def _make_manifest(preset: str, motion_obj: dict) -> dict:
                return {
                    "manifest_version": 1, "canvas": {"width": 1920, "height": 1080},
                    "slides": [{
                        "slideIdx": 1, "backgroundColor": "rgb(246, 242, 234)", "hasBackgroundImage": False,
                        "backgroundImageCss": "", "motionPreset": preset, "transition": "none",
                        "transitionDur": None, "hasVisibleText": True,
                        "items": [{
                            "kind": "text", "rect": {"x": 120, "y": 200, "w": 800, "h": 90}, "align": "left",
                            "motion": motion_obj,
                            "lines": [{
                                "x": 120, "y": 200, "w": 800, "h": 60,
                                "runs": [{
                                    "text": "第一步揭露要点", "fontFamily": "Microsoft YaHei", "fontSize": 36,
                                    "fontWeight": 700, "fontStyle": "normal", "color": "rgb(24, 22, 21)",
                                    "opacity": 1.0, "letterSpacingPx": 0.0,
                                }],
                            }],
                        }],
                        "captureRequests": [],
                    }],
                }

            r_none = html_to_pptx.build_pptx_from_manifest(
                _make_manifest("none", {"clickStep": 1}), td, td / "none.pptx", do_audit=True
            )
            self.assertTrue(r_none["ok"])
            self.assertEqual(r_none["compiled_slides"][0]["click_step_shapes"], 0)

            r_anim_none = html_to_pptx.build_pptx_from_manifest(
                _make_manifest("refined", {"clickStep": 1, "anim": "none"}), td, td / "anim_none.pptx", do_audit=True
            )
            self.assertEqual(r_anim_none["compiled_slides"][0]["click_step_shapes"], 0)

            r_dual = html_to_pptx.build_pptx_from_manifest(
                _make_manifest("refined", {"clickStep": 1, "anim": "float-up"}), td, td / "dual.pptx", do_audit=True
            )
            self.assertTrue(r_dual["ok"])
            # 仅绑定 1 次点击步进，不得同时进自动入场导致 animated_shapes == 2
            self.assertEqual(r_dual["compiled_slides"][0]["click_step_shapes"], 1)
            self.assertEqual(r_dual["compiled_slides"][0]["animated_shapes"], 1)

    def test_deck_shell_js_syntax_shortcuts_sync_guard_print_and_xss(self) -> None:
        html = deck_shell.assemble_deck_html(
            [{"slide_number": 1, "html": '<div data-yf-step="1">步进一</div>'}],
            title="双屏演讲台验证",
        )
        self.assertIn("yf-review-grayscale", html)
        self.assertIn("yf-review-grid", html)
        self.assertIn("yf-motion-badge", html)
        self.assertIn("yf-presenter-drawer", html)
        self.assertIn("BroadcastChannel('yf-ppt-stage-' + stageDeckScope)", html)
        self.assertIn("e.isComposing || e.ctrlKey || e.metaKey || e.altKey", html)
        self.assertIn("tag === 'select'", html)
        self.assertIn("isIsolatedStageMode", html)
        self.assertIn("isSyncTransition", html)
        # @media print 必须隐藏演讲台与审阅浮层
        print_sec = html.split("@media print", 1)[1]
        self.assertIn(".yf-presenter-drawer", print_sec)
        self.assertIn(".yf-grid-overlay", print_sec)

        # 实测 Node 解析 <script> 块，永久杜绝 Python f-string 未转义换行引发 JS SyntaxError
        scripts = re.findall(r"<script(?:\s[^>]*)?>(.*?)</script>", html, flags=re.S | re.I)
        self.assertTrue(scripts)
        node_bin = shutil.which("node")
        if node_bin:
            with tempfile.TemporaryDirectory() as tmp:
                js_path = Path(tmp) / "deck_check.js"
                js_path.write_text("\n;\n".join(scripts), encoding="utf-8")
                chk = subprocess.run([node_bin, "--check", str(js_path)], capture_output=True, text=True, timeout=10)
                self.assertEqual(chk.returncode, 0, f"deck_shell JS 语法报错：{chk.stderr}")

        # XSS 注入检验 & 非 deck_shell 纯静态 HTML 零污染
        evil_meta = {
            "title": '安全测试</script><script>alert(1)</script>',
            "slides": [{
                "title": 'P1 <img src=x onerror=alert(1)>',
                "notes": {"talk": '口播 </script><script>evil()</script>', "duration_sec": 45, "cue": "停顿 2 秒", "qa": ["<b>问题</b>"]},
                "sources": "单字符串来源防拆字",
                "motion_layers": [{"type": "page_turn", "kind": "curtain"}],
            }],
        }
        plain_html = "<!doctype html><html><head></head><body>纯静态页</body></html>"
        self.assertEqual(build._inject_stage_meta_json(plain_html, evil_meta), plain_html)

        injected = build._inject_stage_meta_json(html, evil_meta)
        self.assertNotIn("</script><script>evil()", injected)
        self.assertIn("\\u003c/script>", injected)
        # 二次注入应精准替换而非重复追加
        injected2 = build._inject_stage_meta_json(injected, evil_meta)
        self.assertEqual(injected2.count('id="yf-stage-meta"'), 1)

        # 讲义 HTML XSS 转义、单字符串 sources 保护与 --no-embed 跨目录相对路径
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            shots_dir = td / "verify" / "shots"
            shots_dir.mkdir(parents=True)
            Image.new("RGB", (320, 180), (240, 238, 234)).save(shots_dir / "pptx-s1.png")
            out_dir = td / "dist"
            handout_html = handout.build_handout_html(
                evil_meta, render_dir=shots_dir, embed_images=False, base_dir=out_dir
            )
            self.assertNotIn("<script>alert(1)</script>", handout_html)
            self.assertNotIn("<img src=x onerror=alert(1)>", handout_html)
            self.assertIn("../verify/shots/pptx-s1.png", handout_html)
            self.assertIn("单字符串来源防拆字", handout_html)
            self.assertNotIn("单 · 字 · 符", handout_html)
            formatted = handout.format_speaker_notes_text(evil_meta["slides"][0])
            self.assertIn("建议时长：45 秒", formatted)
            self.assertIn("预埋 Q&A", formatted)

    def test_com_renderer_aspect_ratio_auto_chain_orphan_cleanup_and_fallback(self) -> None:
        self.assertIn("$env:YF_COM_PPTX", com_renderer._PS_COM_EXPORT_SCRIPT)
        self.assertIn("AutomationSecurity = 3", com_renderer._PS_COM_EXPORT_SCRIPT)
        self.assertIn("$origAlerts", com_renderer._PS_COM_EXPORT_SCRIPT)
        self.assertIn("$pres.Close()", com_renderer._PS_COM_EXPORT_SCRIPT)

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1. 3:4 竖版 PPTX 必须保持 1080x1440，绝不强拉为 1920x1080
            portrait_p = td / "portrait.pptx"
            prs_p = Presentation()
            prs_p.slide_width = Emu(1080 * 6350)
            prs_p.slide_height = Emu(1440 * 6350)
            prs_p.slides.add_slide(prs_p.slide_layouts[6])
            prs_p.save(str(portrait_p))
            self.assertEqual(com_renderer._resolve_pptx_export_size(portrait_p, None, None), (1080, 1440))

            # 2. 4:3 PPTX 保持 1440x1080
            four_three_p = td / "classic.pptx"
            prs_43 = Presentation()
            prs_43.slide_width = Emu(1440 * 6350)
            prs_43.slide_height = Emu(1080 * 6350)
            prs_43.slides.add_slide(prs_43.slide_layouts[6])
            prs_43.save(str(four_three_p))
            self.assertEqual(com_renderer._resolve_pptx_export_size(four_three_p, None, None), (1440, 1080))

            # 3. 含恶意字符文件名 + auto 模式下 PowerPoint 运行失败自动降级 WPS
            pptx_p = td / "汇报 '; Write-Output HACKED '.pptx"
            prs = Presentation()
            prs.slide_width = Emu(1920 * 6350)
            prs.slide_height = Emu(1080 * 6350)
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.save(str(pptx_p))
            out_dir = td / "shots"

            called_progids: list[str] = []

            def _pp_fail_wps_ok(cmd, env=None, **_kw):
                called_progids.append(env["YF_COM_PROGID"])
                if env["YF_COM_PROGID"] == "PowerPoint.Application":
                    return subprocess.CompletedProcess(cmd, 1, "", "COM license error")
                staging = Path(env["YF_COM_OUT"])
                Image.new("RGB", (160, 90), (240, 238, 234)).save(staging / "pptx-s1.png")
                return subprocess.CompletedProcess(cmd, 0, "OK:1\n", "")

            with patch("com_renderer.sys.platform", "win32"), \
                 patch("com_renderer.detect_available_backends", return_value={"powerpoint": True, "wps": True, "libreoffice": True}), \
                 patch("com_renderer._list_pids_by_name", return_value=set()), \
                 patch("com_renderer.subprocess.run", side_effect=_pp_fail_wps_ok):
                res = com_renderer.render_pptx_via_com(pptx_p, out_dir, backend="auto")
                self.assertTrue(res["ok"], res)
                self.assertEqual(res["renderer"], "wps-com")
                self.assertEqual(called_progids, ["PowerPoint.Application", "KWPP.Application"])

            # 4. 超时时仅清理本次新增孤儿 PID，绝不误杀用户既有 PID
            killed_calls: list[int] = []
            with patch("com_renderer.sys.platform", "win32"), \
                 patch("com_renderer.detect_available_backends", return_value={"powerpoint": True, "wps": False, "libreoffice": True}), \
                 patch("com_renderer._list_pids_by_name", side_effect=[{101}, {101, 202}]), \
                 patch("com_renderer.subprocess.run", side_effect=subprocess.TimeoutExpired(["powershell.exe"], 15)), \
                 patch("com_renderer._kill_orphan_pids", wraps=com_renderer._kill_orphan_pids) as spy_kill:
                with patch("subprocess.run") as _:
                    pass
                # 单独测 _kill_orphan_pids 差集保护
            with patch("com_renderer._list_pids_by_name", return_value={101, 202}), \
                 patch("com_renderer.subprocess.run") as mock_tk:
                orphans = com_renderer._kill_orphan_pids("POWERPNT", {101})
                self.assertEqual(orphans, [202])
                mock_tk.assert_called_once()
                self.assertIn("202", mock_tk.call_args[0][0])
                self.assertNotIn("101", mock_tk.call_args[0][0])

            # 5. verify_deck.render_pptx_to_pngs auto 模式下 COM 全失败无缝回退 LibreOffice
            with patch("verify_deck.sys.platform", "win32"), \
                 patch("com_renderer.render_pptx_via_com", return_value={"ok": False, "renderer": "wps-com", "error": "boom", "images": []}), \
                 patch("verify_deck.find_soffice", return_value=None):
                res_fb = verify_deck.render_pptx_to_pngs(pptx_p, out_dir, render_backend="auto")
                self.assertFalse(res_fb["ok"])
                self.assertNotEqual(res_fb["renderer"], "wps-com")

    def test_only_slides_parser_text_review_bbox_pct_and_defect_crops_alignment(self) -> None:
        self.assertEqual(build.parse_only_slides_spec("3,7", 10), {3, 7})
        self.assertEqual(build.parse_only_slides_spec("2-4,8", 10), {2, 3, 4, 8})
        for bad in ("0", "11", "5-2", "abc", "1-12"):
            with self.assertRaises(ValueError):
                build.parse_only_slides_spec(bad, 10)

        # 验证 text_review.detect_layout_overlaps 实际输出 bbox_pct
        prs = Presentation()
        w_emu, h_emu = int(1920 * 6350), int(1080 * 6350)
        prs.slide_width, prs.slide_height = Emu(w_emu), Emu(h_emu)
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        tb1 = sl.shapes.add_textbox(Emu(int(200 * 6350)), Emu(int(200 * 6350)), Emu(int(600 * 6350)), Emu(int(200 * 6350)))
        tb1.text = "第一段重叠正文"
        tb2 = sl.shapes.add_textbox(Emu(int(350 * 6350)), Emu(int(240 * 6350)), Emu(int(600 * 6350)), Emu(int(200 * 6350)))
        tb2.text = "第二段重叠正文"
        leaves = [
            (tb1, int(tb1.left), int(tb1.top), int(tb1.width), int(tb1.height)),
            (tb2, int(tb2.left), int(tb2.top), int(tb2.width), int(tb2.height)),
        ]
        ov_hits = text_review.detect_layout_overlaps(leaves, w_emu, h_emu, page=1, timed=False)
        self.assertEqual(len(ov_hits), 1)
        self.assertIn("bbox_pct", ov_hits[0])
        self.assertEqual(len(ov_hits[0]["bbox_pct"]), 4)

        # 验证 bbox_pct（0..100）、verify_deck xyxy bbox、半分辨率/4K 映射与完全越界防 2x2 碎块
        r_pct = defect_crops._resolve_crop_rect([10.0, 20.0, 40.0, 30.0], 1920, 1080, box_kind="pct")
        self.assertGreater(r_pct[2] - r_pct[0], 600)
        self.assertLess(r_pct[0], 200)

        r_xyxy_half = defect_crops._resolve_crop_rect(
            [200, 100, 600, 300], 960, 540, box_kind="xyxy", canvas_w=1920.0, canvas_h=1080.0
        )
        # 200..600 @ 1920 映射到 960 应居中在 100..300
        self.assertLess(r_xyxy_half[0], 110)
        self.assertGreater(r_xyxy_half[2], 290)
        self.assertLess(r_xyxy_half[2], 420)

        r_oob = defect_crops._resolve_crop_rect([5000, 5000, 200, 100], 960, 540, box_kind="xywh")
        self.assertEqual(r_oob, (0, 0, 960, 540))

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            Image.new("RGB", (960, 540), (245, 242, 236)).save(td / "pptx-s1.png")
            # 同时覆盖 first-draft (bbox_pct) 与 verify_deck (issue_details + contrast_issues + card_overflow_issues)
            combined_report = {
                "canvas": {"width": 1920, "height": 1080},
                "quality": {
                    "layout_overlaps": ov_hits,
                    "background_risks": [{"page": 1, "reason": "压在图片上", "bbox_pct": [15.0, 25.0, 30.0, 20.0]}],
                },
                "issue_details": [{"page": 1, "code": "headline-scale", "bbox": [100, 80, 900, 220]}],
                "html": {
                    "slides": [{
                        "slide": 1,
                        "contrast_issues": [{"x": 120, "y": 400, "w": 320, "h": 80}],
                        "card_overflow_issues": [{"bbox": [600, 300, 1100, 600]}],
                    }],
                },
            }
            out_sheet = td / "defect-crops.png"
            res = defect_crops.build_defect_crop_sheet(td, combined_report, out_sheet)
            self.assertTrue(res["ok"])
            self.assertEqual(res["count"], 5)
            self.assertTrue(out_sheet.is_file())

    def test_wave3_stdlib_python_S_compatibility(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(REPO / 'scripts')!r}); "
            "import com_renderer, handout, defect_crops; "
            "h = handout.build_handout_html({'title':'T','slides':[{'title':'S1','notes':'abc'}]}); "
            "print(len(com_renderer.BACKEND_CHOICES), 'S1' in h, callable(defect_crops.extract_defect_regions))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("4 True True", proc.stdout)


if __name__ == "__main__":
    unittest.main()
