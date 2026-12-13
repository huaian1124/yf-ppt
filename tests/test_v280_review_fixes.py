"""v2.8.0 全量复审回归测试：逐条覆盖 12 组数据安全、防静默篡改与验收门禁缺陷。"""
from __future__ import annotations

import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import export_images
from html_to_pptx import _apply_slide_transition
from motion_kit import apply_deck_motion_layers
from motion_kit.ooxml import px
from scripts import build
from tests._inproc import call_main
from tests import run_all
import verify_first_draft


def _preview_data(deck: Path) -> dict:
    html = (deck / "review.html").read_text(encoding="utf-8")
    m = re.search(r'<script type="application/json" id="project">(.*?)</script>', html, re.S)
    assert m is not None
    return json.loads(m[1])


def _make_img(path: Path, size: tuple[int, int], color: tuple[int, int, int]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fmt = "PNG" if path.suffix.lower() == ".png" else "JPEG"
    Image.new("RGB", size, color).save(path, format=fmt)


def _add_tb(slide, x: float, y: float, w: float, h: float, text: str, pt: float, color: str = "1D1D1F", bold: bool = False):
    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = "Noto Sans SC"
    r.font.size = Pt(pt)
    r.font.bold = bold
    r.font.color.rgb = RGBColor.from_string(color)
    return tb


def _build_clean_morph_deck(slide_count: int, page_texts: list[list[tuple[str, float, float]]], *, bg: str = "F5F5F7") -> Presentation:
    """构造带合法 Morph 锚点的演示稿；page_texts 元素为 (text, pt, y_px)。"""
    prs = Presentation()
    prs.slide_width = px(1920)
    prs.slide_height = px(1080)
    blank = prs.slide_layouts[6]
    for idx in range(slide_count):
        sl = prs.slides.add_slide(blank)
        sl.background.fill.solid()
        sl.background.fill.fore_color.rgb = RGBColor.from_string(bg)
        if idx > 0:
            _apply_slide_transition(sl, "morph", 760, native_morph=True)
        anchor = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(1360 - idx * 60), px(180 + idx * 50), px(360), px(220))
        anchor.name = "!!hero-card"
        anchor.fill.solid()
        anchor.fill.fore_color.rgb = RGBColor.from_string("0062CE")
        anchor.line.fill.background()
        for t_idx, (txt, pt, y_px) in enumerate(page_texts[idx]):
            _add_tb(sl, 120, y_px, 1080, 110, txt, pt, bold=(t_idx == 0))
    return prs


def _extract_all_text(pptx_path: Path) -> str:
    prs = Presentation(pptx_path)
    chunks: list[str] = []
    for sl in prs.slides:
        for sh in sl.shapes:
            if sh.has_text_frame and sh.text.strip():
                chunks.append(sh.text.strip())
    return "\n".join(chunks)


class V280ReviewFixesTests(unittest.TestCase):
    # --- 1. 组图导出防误删重用源图 ---
    def test_01_export_images_rejects_overlapping_source_without_deleting_input_or_zip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            ref1 = deck / "assets/reference/s1.png"
            _make_img(ref1, (1920, 1080), (210, 40, 40))
            res1 = export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertTrue(res1["ok"])

            img01 = deck / "dist/images/01.png"
            zip_path = deck / "dist/images.zip"
            orig_png_sha = hashlib.sha256(img01.read_bytes()).hexdigest()
            orig_zip_sha = hashlib.sha256(zip_path.read_bytes()).hexdigest()

            # 重用 dist/images/01.png 作为下一次输入并输出至同一目录 → 必须提前中止且原图与旧 ZIP 毫发无损
            with self.assertRaises(ValueError) as ctx:
                export_images.export_deck_images(deck_dir=deck, inputs=[img01], ratio="16:9")
            self.assertIn("重合", str(ctx.exception))
            self.assertTrue(img01.is_file())
            self.assertEqual(hashlib.sha256(img01.read_bytes()).hexdigest(), orig_png_sha)
            self.assertEqual(hashlib.sha256(zip_path.read_bytes()).hexdigest(), orig_zip_sha)

    # --- 2. 导出替换失败时事务回滚恢复上一版一致状态 ---
    def test_02_export_failure_rolls_back_all_replaced_files_atomically(self) -> None:
        for locked_suffix in (".yf.json", "deck.html", ".first-draft.json"):
            with self.subTest(locked=locked_suffix), tempfile.TemporaryDirectory() as tmp:
                deck = Path(tmp)
                (deck / "web").mkdir()
                entry = deck / "web/index.html"
                entry.write_text("<!doctype html><html><head></head><body>第一阶段成果</body></html>", encoding="utf-8")
                meta = {
                    "title": "年度技术复盘",
                    "canvas": [1920, 1080],
                    "slides": [{"title": f"第 {i} 页"} for i in range(1, 5)],
                }
                (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

                version_tag = {"v": "第一阶段成果"}

                def _fake_compile(_src: Path, out: Path, **_kw) -> dict:
                    prs = _build_clean_morph_deck(4, [
                        [(f"年度技术复盘 · {version_tag['v']}", 34, 180), ("覆盖 12 条产线与 99.5% 稳定性。", 16, 320)],
                        [("核心架构指标", 32, 180), ("吞吐提升 2.4 倍，延迟降至 180 毫秒。", 16, 320)],
                        [("交付效率提升", 32, 180), ("缺陷率下降 48%，单月发布 16 次。", 16, 320)],
                        [("下一步行动结论", 32, 180), ("负责人：平台组，排期本周完成压测验收。", 16, 320)],
                    ])
                    prs.save(out)
                    return {"ok": True}

                with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                    build.main(["first-draft", str(deck)])

                tracked = [
                    deck / "dist/deck.pptx",
                    deck / "dist/deck.html",
                    deck / "dist/deck.pptx.yf.json",
                    deck / "dist/deck.first-draft.json",
                    deck / "dist/.yf-latest-pptx.json",
                    deck / "web/.yf-preview.html",
                    deck / "review.html",
                ]
                v1_hashes = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in tracked}

                # 修改正文至第二阶段，并在事务提交替换指定目标时模拟 Windows PermissionError
                version_tag["v"] = "第二阶段成果"
                entry.write_text("<!doctype html><html><head></head><body>第二阶段成果</body></html>", encoding="utf-8")
                real_replace = Path.replace

                def _guarded_replace(self_p: Path, target: Path):
                    if str(target).endswith(locked_suffix):
                        raise PermissionError(f"模拟文件被占用: {target}")
                    return real_replace(self_p, target)

                with (
                    patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile),
                    patch.object(Path, "replace", _guarded_replace),
                ):
                    with self.assertRaises(PermissionError):
                        build.main(["first-draft", str(deck)])

                # 失败后全部 5 个文件的 SHA-256 必须 100% 回滚为第一版
                for p in tracked:
                    self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(), v1_hashes[p.name], f"{p.name} 未回滚")
                # 还原输入正文后预览仍能校验通过并下载上一版
                entry.write_text("<!doctype html><html><head></head><body>第一阶段成果</body></html>", encoding="utf-8")
                build.main(["preview", str(deck)])
                model = _preview_data(deck)
                self.assertEqual(model["pptx"], "dist/deck.pptx")
                self.assertEqual(model["pptxSha256"], v1_hashes["deck.pptx"])

    # --- 3. 智能尾页严禁捏造未提供的任务、负责人和日期，且严格模式阻断空行动单 ---
    def test_03_empty_actions_never_fabricates_tasks_and_strict_audit_blocks(self) -> None:
        for empty_val in ([], None):
            with self.subTest(actions=empty_val), tempfile.TemporaryDirectory() as tmp:
                deck_dir = Path(tmp)
                (deck_dir / "web").mkdir()
                (deck_dir / "web/theme.json").write_text('{"palette":"apple-keynote"}', encoding="utf-8")
                prs = _build_clean_morph_deck(4, [
                    [("Q3 算力预算立项评审", 34, 180), ("申请预算 380 万元扩容 20 节点。", 16, 320)],
                    [("性能压测数据", 32, 180), ("吞吐提升 2.1 倍，P99 延迟 190 毫秒。", 16, 320)],
                    [("投入产出分析", 32, 180), ("预计 9 个月收回全部硬件投入。", 16, 320)],
                    [],
                ])
                meta = {
                    "title": "Q3 算力预算立项评审",
                    "canvas": [1920, 1080],
                    "slides": [
                        {"title": "Q3 算力预算立项评审"},
                        {"title": "性能压测数据"},
                        {"title": "投入产出分析"},
                        {
                            "title": "决策结论",
                            "motion_layers": [{
                                "type": "smart_finale",
                                "mode": "auto",
                                "headline": "建议批准首期算力采购预算",
                                "summary": "具体落地排期由评审会现场拍板。",
                                "actions": empty_val,
                            }],
                        },
                    ],
                }
                apply_deck_motion_layers(prs, meta, deck_dir)
                out = deck_dir / "empty_actions.pptx"
                prs.save(out)

                full_txt = _extract_all_text(out)
                for fabricated in ("工程团队", "质量评审组", "项目负责人", "本周五", "下周三", "T+14天"):
                    self.assertNotIn(fabricated, full_txt, f"尾页捏造了未提供的字段: {fabricated}")

                rep = verify_first_draft.audit(out, strict_aesthetic=True)
                self.assertFalse(rep["ok"], "空行动项决策尾页不应在严格模式下放行")
                self.assertIn("finale-scene-mismatch", rep["rule_tiers"]["blocking"])

    # --- 4. 尾页超额条目拒绝静默丢弃 + 数字 0 完整保留 ---
    def test_04_finale_rejects_overflow_items_and_preserves_numeric_zero(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp)
            (deck_dir / "web").mkdir()
            (deck_dir / "web/theme.json").write_text('{"palette":"apple-keynote"}', encoding="utf-8")

            # 4A. 5 条业务行动 → 必须显式报错并列出被丢弃项「关闭试验场地」
            prs5 = _build_clean_morph_deck(1, [[]])
            actions5 = [
                {"action": f"任务 {i}", "owner": "架构组", "due": f"第{i}周", "tag": "执行"}
                for i in range(1, 5)
            ] + [{"action": "关闭试验场地", "owner": "运维组", "due": "月底", "tag": "收尾"}]
            with self.assertRaises(ValueError) as ctx5:
                apply_deck_motion_layers(prs5, {
                    "title": "Q3 预算立项评审",
                    "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{"type": "decision_finale", "headline": "拍板结论", "actions": actions5}]}],
                }, deck_dir)
            self.assertIn("关闭试验场地", str(ctx5.exception))

            # 4B. 4 条业务行动 + 数字 0 均完整回读
            prs4 = _build_clean_morph_deck(1, [[]])
            actions4 = [
                {"action": "冻结接口规格", "owner": "架构组", "due": "本周五", "tag": "待拍板"},
                {"action": "完成压力测试", "owner": "测试组", "due": "下周二", "tag": "执行"},
                {"action": "允许线上回滚次数上限", "owner": "发布组", "due": 0, "tag": 0},
                {"action": "签署交付验收单", "owner": "项目组", "due": "下周五", "tag": "验收"},
            ]
            apply_deck_motion_layers(prs4, {
                "title": "Q3 预算立项评审",
                "canvas": [1920, 1080],
                "slides": [{"title": "尾页", "motion_layers": [{"type": "decision_finale", "headline": "拍板结论", "actions": actions4}]}],
            }, deck_dir)
            p4 = deck_dir / "act4.pptx"
            prs4.save(p4)
            txt4 = _extract_all_text(p4)
            for must in ("冻结接口规格", "完成压力测试", "允许线上回滚次数上限", "签署交付验收单", "节点：0"):
                self.assertIn(must, txt4)

            # 4C. 4 项答辩记忆锚 → 报错列出超额项；3 项含数字 0 → 完整保留 "0"
            prs_def4 = _build_clean_morph_deck(1, [[]])
            anchors4 = [
                {"value": 0, "label": "严重错误次数"},
                {"value": "99.4%", "label": "产线实测良率"},
                {"value": "3 项", "label": "受理专利"},
                {"value": "12 月", "label": "额外第四指标"},
            ]
            with self.assertRaises(ValueError) as ctx_d:
                apply_deck_motion_layers(prs_def4, {
                    "title": "毕业论文答辩",
                    "canvas": [1920, 1080],
                    "slides": [{"title": "答辩尾页", "motion_layers": [{"type": "defense_finale", "line1": "立足实证", "line2": "零失误交付", "anchors": anchors4}]}],
                }, deck_dir)
            self.assertIn("额外第四指标", str(ctx_d.exception))

            prs_def3 = _build_clean_morph_deck(1, [[]])
            apply_deck_motion_layers(prs_def3, {
                "title": "毕业论文答辩",
                "canvas": [1920, 1080],
                "slides": [{"title": "答辩尾页", "motion_layers": [{"type": "defense_finale", "line1": "立足实证", "line2": "零失误交付", "anchors": anchors4[:3]}]}],
            }, deck_dir)
            p_def3 = deck_dir / "def3.pptx"
            prs_def3.save(p_def3)
            lines = _extract_all_text(p_def3).splitlines()
            self.assertIn("0", lines, f"数字 0 在答辩记忆锚中变为空白: {lines}")
            self.assertIn("严重错误次数", lines)

    # --- 5. 同名替换或删除动效图片使摘要与预览失效 ---
    def test_05_replacing_or_deleting_motion_layer_image_invalidates_digest_and_preview(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "dist").mkdir()
            img_path = deck / "assets/media/scene.jpg"
            _make_img(img_path, (1920, 1080), (220, 30, 30))
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>动效图测试</body></html>", encoding="utf-8")
            meta = {
                "title": "动效图摘要测试",
                "canvas": [1920, 1080],
                "slides": [{
                    "title": "主场景",
                    "motion_layers": [{"type": "parallax_frame", "image": "assets/media/scene.jpg", "state": "full"}],
                }],
            }
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            build.main(["export", str(deck), "--html-only"])

            bundled = (deck / "dist/deck.html").read_bytes()
            pptx_path = deck / "dist/deck.pptx"
            pptx_path.write_bytes(b"red-image-pptx")
            d_red = build.pptx_input_digest(bundled, meta, deck)
            pptx_path.with_suffix(".yf.json").write_text(
                json.dumps({"input": d_red, "output": hashlib.sha256(pptx_path.read_bytes()).hexdigest()}),
                encoding="utf-8",
            )
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["pptx"], "dist/deck.pptx")

            # 同名覆盖为蓝色图 → 摘要必变，预览立即隐藏旧 PPTX 并提示待导出
            _make_img(img_path, (1920, 1080), (30, 80, 220))
            d_blue = build.pptx_input_digest(bundled, meta, deck)
            self.assertNotEqual(d_red, d_blue)
            build.main(["preview", str(deck)])
            m_blue = _preview_data(deck)
            self.assertEqual(m_blue["pptx"], "")
            self.assertIn("PPTX 待重新导出", m_blue["exportNotice"])

            # 删除图片也同样失效
            img_path.unlink()
            self.assertNotEqual(d_blue, build.pptx_input_digest(bundled, meta, deck))

    # --- 6. 发布门禁拒绝空目录、零测试、缺少必需测试组 ---
    def test_06_release_gate_blocks_empty_test_dir_and_missing_required_groups(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            empty_dir = Path(tmp)
            with (
                patch.object(run_all, "TESTS_DIR", empty_dir),
                patch.object(run_all, "_probe_modules", return_value={"playwright", "cv2", "scipy", "pymupdf"}),
                patch.object(run_all, "_probe_binary", return_value="fake-ffmpeg"),
                patch("shutil.which", return_value="fake-node"),
            ):
                proc = call_main(run_all.main, ["--json", "--release-gate"])
                self.assertEqual(proc.returncode, 1)
                data = json.loads(proc.stdout)
                self.assertFalse(data["ok"])
                self.assertFalse(data["release_gate_passed"])
                self.assertEqual(data["jobs"], 0)
                self.assertEqual(data["total_tests"], 0)
                required = {f.stem for f in Path(__file__).parent.glob("test_*.py")} | {"dsh_plugin.test.mjs"}
                self.assertEqual(set(data["missing_required_groups"]), required)
                self.assertTrue(any("jobs=0" in v for v in data["gate_violations"]))

    # --- 7. 全屏动效照片按真实可见面积检查，双维度报告源图与嵌入图分辨率 ---
    def test_07_motion_layer_fullbleed_photo_reports_source_and_embedded_resolution(self) -> None:
        cases = [
            ((1280, 720), "below-1080p", False, False, 1280),
            ((1920, 1080), "1080p-only", True, False, 1920),
            ((2560, 1440), "2k+", True, True, 2560),
        ]
        for size, exp_tier, exp_1080, exp_2k, exp_w in cases:
            with self.subTest(size=size), tempfile.TemporaryDirectory() as tmp:
                deck_dir = Path(tmp)
                (deck_dir / "web").mkdir()
                (deck_dir / "web/theme.json").write_text('{"palette":"ink-studio"}', encoding="utf-8")
                img_p = deck_dir / "assets/media/bg.jpg"
                _make_img(img_p, size, (25, 40, 70))

                prs = _build_clean_morph_deck(1, [[("视差背景实测 2027", 34, 220)]], bg="151311")
                meta = {
                    "title": "动效图分辨率校验",
                    "canvas": [1920, 1080],
                    "slides": [{
                        "title": "视差背景",
                        "motion_layers": [{"type": "parallax_frame", "image": "assets/media/bg.jpg", "state": "full"}],
                    }],
                }
                apply_deck_motion_layers(prs, meta, deck_dir)
                out = deck_dir / "pframe.pptx"
                prs.save(out)

                rep = verify_first_draft.audit(out, strict_aesthetic=True)
                ar = rep["quality"]["asset_resolution"]
                self.assertEqual(ar["fullbleed_images_checked"], 1)
                self.assertEqual(ar["min_source_width_px"], exp_w)
                self.assertEqual(ar["min_embedded_width_px"], exp_w)
                self.assertEqual(ar["tier"], exp_tier)
                self.assertEqual(ar["meets_1080p"], exp_1080)
                self.assertEqual(ar["meets_2k"], exp_2k)
                self.assertEqual(rep["quality"]["hi_res_2k_ready"], exp_2k)

        # 仅含局部小图时应标为 partial-raster，而非 vector-only
        with tempfile.TemporaryDirectory() as tmp:
            prs_small = _build_clean_morph_deck(1, [[("局部插图页 99%", 32, 200)]])
            buf = BytesIO()
            Image.new("RGB", (600, 400), (40, 90, 160)).save(buf, format="PNG")
            buf.seek(0)
            prs_small.slides[0].shapes.add_picture(buf, px(1200), px(520), px(480), px(320))
            out_s = Path(tmp) / "partial.pptx"
            prs_small.save(out_s)
            ar_s = verify_first_draft.audit(out_s)["quality"]["asset_resolution"]
            self.assertEqual(ar_s["fullbleed_images_checked"], 0)
            self.assertEqual(ar_s["raster_images_checked"], 1)
            self.assertEqual(ar_s["tier"], "partial-raster")

    # --- 8. 页码剔除一致、日期不单作行动证据、3 页短稿致谢拦截 ---
    def test_08_page_number_variants_consistent_and_three_slide_thank_you_blocked(self) -> None:
        for page_tag in ("", "04 / 04", "04/04"):
            with self.subTest(page_tag=page_tag), tempfile.TemporaryDirectory() as tmp:
                last_items = [("让每一次投入都值得", 34, 300)]
                if page_tag:
                    last_items.append((page_tag, 12, 970))
                prs = _build_clean_morph_deck(4, [
                    [("Q3 研发预算立项评审", 34, 180), ("申请预算 320 万元用于产线升级。", 16, 320)],
                    [("瓶颈分析", 32, 180), ("现网响应延迟高达 420 毫秒。", 16, 320)],
                    [("成本收益", 32, 180), ("年度节约运维人力成本 140 万元。", 16, 320)],
                    last_items,
                ])
                out = Path(tmp) / "pnum.pptx"
                prs.save(out)
                rep = verify_first_draft.audit(out, strict_aesthetic=True)
                self.assertFalse(rep["ok"], f"页码写法 {page_tag!r} 不应放行业务抒情尾页")
                self.assertIn("finale-scene-mismatch", rep["rule_tiers"]["blocking"])

        # 3 页独立短稿仅以「感谢观看！」收尾同样必须拦截
        with tempfile.TemporaryDirectory() as tmp:
            prs3 = _build_clean_morph_deck(3, [
                [("语音识别引擎分享", 34, 180), ("覆盖 8 种方言，字错率降至 3.2%。", 16, 320)],
                [("端侧推理优化", 32, 180), ("模型量化后内存占用缩减 61%。", 16, 320)],
                [("感谢观看！", 42, 360), ("03/03", 12, 970)],
            ])
            out3 = Path(tmp) / "three_ty.pptx"
            prs3.save(out3)
            rep3 = verify_first_draft.audit(out3, strict_aesthetic=True)
            self.assertFalse(rep3["ok"])
            self.assertIn("generic-thank-you-finale", rep3["rule_tiers"]["blocking"])

    # --- 9. 组合内文本递归检查 + 14pt 统一阈值（12pt/13.5pt 阻断，14pt 通过） ---
    def test_09_grouped_and_top_level_body_font_enforce_exact_14pt_floor(self) -> None:
        for grouped in (False, True):
            for pt_val, should_pass in ((12.0, False), (13.5, False), (14.0, True)):
                with self.subTest(grouped=grouped, pt=pt_val), tempfile.TemporaryDirectory() as tmp:
                    prs = _build_clean_morph_deck(1, [[("正文投影可读性实测 2027", 34, 160)]])
                    sl = prs.slides[0]
                    if not grouped:
                        _add_tb(sl, 120, 340, 960, 120, "这是一段超过八个字符的常规正文内容用于校验十四磅硬下限。", pt_val)
                    else:
                        grp = sl.shapes.add_group_shape()
                        tb = grp.shapes.add_textbox(px(120), px(340), px(960), px(120))
                        r = tb.text_frame.paragraphs[0].add_run()
                        r.text = "这是一段放在组合对象内部的常规正文文本用于校验递归字号检查。"
                        r.font.name = "Noto Sans SC"
                        r.font.size = Pt(pt_val)
                        r.font.color.rgb = RGBColor.from_string("1D1D1F")
                    out = Path(tmp) / "font_check.pptx"
                    prs.save(out)
                    rep = verify_first_draft.audit(out, strict_aesthetic=True)
                    self.assertEqual(rep["ok"], should_pass, f"grouped={grouped}, pt={pt_val}, rep={rep['errors']}")
                    if not should_pass:
                        self.assertIn("small-body-font", rep["rule_tiers"]["blocking"])
                    else:
                        self.assertNotIn("small-body-font", rep["quality"]["anti_ai_flags"])

    # --- 10. 组图 ZIP 输入清单与预览一致性校验 ---
    def test_10_preview_invalidates_stale_images_zip_on_replace_or_reorder(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>组图联动</body></html>", encoding="utf-8")
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (220, 30, 30))
            _make_img(deck / "assets/reference/s2.png", (1920, 1080), (30, 180, 60))
            meta = {"title": "组图一致性", "ratio": "16:9", "slides": [{"title": "页1"}, {"title": "页2"}]}
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "dist/images.zip")

            # 同名替换为蓝图 → 隐藏旧 ZIP 并提示组图待重新导出
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (30, 60, 220))
            build.main(["preview", str(deck)])
            m_stale = _preview_data(deck)
            self.assertEqual(m_stale["images"], "")
            self.assertIn("组图", m_stale["exportNotice"])

            # 重新导出后恢复下载
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "dist/images.zip")

            # 删除第二页参考图 → 再次隐藏旧 ZIP
            (deck / "assets/reference/s2.png").unlink()
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "")

    # --- 11. .yf-latest-pptx.json 空值/损坏容错 ---
    def test_11_corrupted_or_null_latest_pointer_falls_back_gracefully(self) -> None:
        for raw_content in ("null", "[]", '{"name": ""}', "{not-json"):
            with self.subTest(raw=raw_content), tempfile.TemporaryDirectory() as tmp:
                deck = Path(tmp)
                (deck / "web").mkdir()
                (deck / "dist").mkdir()
                (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>容错测试</body></html>", encoding="utf-8")
                meta = {"title": "指针容错", "slides": [{"title": "示例"}]}
                (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
                build.main(["export", str(deck), "--html-only"])

                # 写入合法默认回执，同时污染 .yf-latest-pptx.json
                bundled = (deck / "dist/deck.html").read_bytes()
                pptx_path = deck / "dist/deck.pptx"
                pptx_path.write_bytes(b"valid-default-pptx")
                pptx_path.with_suffix(".yf.json").write_text(
                    json.dumps({
                        "input": build.pptx_input_digest(bundled, meta, deck),
                        "output": hashlib.sha256(pptx_path.read_bytes()).hexdigest(),
                    }),
                    encoding="utf-8",
                )
                (deck / "dist/.yf-latest-pptx.json").write_text(raw_content, encoding="utf-8")

                proc = call_main(build.main, ["preview", str(deck)])
                self.assertEqual(proc.returncode, 0, proc.stderr)
                model = _preview_data(deck)
                self.assertEqual(model["pptx"], "dist/deck.pptx")
                self.assertIn("最近导出记录", model["exportNotice"])

    # --- 12. 保留合法产品/固件版本号，仅阻断工具草稿语境 ---
    def test_12_legitimate_product_semver_passes_while_tool_draft_still_blocked(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 合法产品版本号：严格模式必须通过（仅给 advisory 轻提示）
            for title, expect_warn in (("固件 1.2.3 更新说明", False), ("固件 v1.2.3 更新说明", True)):
                prs = _build_clean_morph_deck(2, [
                    [(title, 36, 180), ("本次升级修复 4 项实时通信抖动问题。", 16, 320)],
                    [("升级实测结果", 32, 180), ("产线连续运行 72 小时零丢包。", 16, 320)],
                ])
                out = Path(tmp) / f"ver_{int(expect_warn)}.pptx"
                prs.save(out)
                rep = verify_first_draft.audit(out, strict_aesthetic=True)
                self.assertTrue(rep["ok"], f"{title} 不应被误阻断: {rep['errors']}")
                self.assertNotIn("tool-or-demo-leak", rep["quality"]["anti_ai_flags"])
                if expect_warn:
                    self.assertIn("standalone-version-tag", rep["rule_tiers"]["advisory"])
                else:
                    self.assertNotIn("standalone-version-tag", rep["quality"]["anti_ai_flags"])

            # 明确工具/草稿版本号仍必须阻断
            for bad_title in ("yf-PPT v2.8.0 自测样例", "v2.8.0 内部草稿"):
                prs_b = _build_clean_morph_deck(1, [[(bad_title, 34, 180)]])
                out_b = Path(tmp) / "bad_ver.pptx"
                prs_b.save(out_b)
                rep_b = verify_first_draft.audit(out_b, strict_aesthetic=True)
                self.assertFalse(rep_b["ok"], f"{bad_title} 应被严格模式阻断")
                self.assertIn("tool-or-demo-leak", rep_b["rule_tiers"]["blocking"])


if __name__ == "__main__":
    unittest.main()
