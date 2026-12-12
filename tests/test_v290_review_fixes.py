"""v2.9.0 全量复审回归测试：逐条覆盖 9 组数据防删、双预览原子事务、调页序、尾页强校验、回执解耦、有效裁切宽、继承字号/英文致谢、python -S 标准库导出与 Node 跳过计数。"""
from __future__ import annotations

import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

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


def _build_morph_deck(slide_count: int, page_texts: list[list[tuple[str, float, float]]], *, bg: str = "F5F5F7") -> Presentation:
    prs = Presentation()
    prs.slide_width = px(1920)
    prs.slide_height = px(1080)
    blank = prs.slide_layouts[6]
    fg = "F4EFE6" if bg.upper() in ("151311", "13161B") else "1D1D1F"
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
            _add_tb(sl, 120, y_px, 1080, 110, txt, pt, color=fg, bold=(t_idx == 0))
    return prs


class V290ReviewFixesTests(unittest.TestCase):
    # --- 1. 组图只清理「同目录 + 清单在册 + 内容未改」旧产物 ---
    def test_01_export_images_protects_manual_dir_change_and_modified_pngs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (220, 40, 40))
            _make_img(deck / "assets/reference/s2.png", (1920, 1080), (40, 180, 60))

            # ① 首次导出（无清单）：预先在 dist/images 放手工 99.png → 必须完好保留
            manual_99 = deck / "dist/images/99.png"
            _make_img(manual_99, (400, 300), (10, 10, 10))
            sha_99 = hashlib.sha256(manual_99.read_bytes()).hexdigest()
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertTrue(manual_99.is_file(), "首次导出误删手工 99.png")
            self.assertEqual(hashlib.sha256(manual_99.read_bytes()).hexdigest(), sha_99)
            self.assertTrue((deck / "dist/images/02.png").is_file())

            # ② 换目录减页导出（沿用同一 ZIP 路径，换到 dist/alt_images 并提前放手工 02.png）→ 新旧 02.png 均不得删
            alt_dir = deck / "dist/alt_images"
            alt_02 = alt_dir / "02.png"
            _make_img(alt_02, (800, 600), (90, 90, 200))
            sha_alt_02 = hashlib.sha256(alt_02.read_bytes()).hexdigest()
            export_images.export_deck_images(
                deck_dir=deck,
                inputs=[deck / "assets/reference/s1.png"],
                out_dir=alt_dir,
                out_zip=deck / "dist/images.zip",
                ratio="16:9",
            )
            self.assertTrue(alt_02.is_file(), "换目录后误删新目录手工 02.png")
            self.assertEqual(hashlib.sha256(alt_02.read_bytes()).hexdigest(), sha_alt_02)
            self.assertTrue((deck / "dist/images/02.png").is_file())

            # ③ 同目录手工修改旧 02.png 后减页导出 → 保留并告知（独立目录避免与②换目录测试串用清单）
            mod_dir = deck / "dist/mod_images"
            mod_zip = deck / "dist/mod_images.zip"
            export_images.export_deck_images(deck_dir=deck, out_dir=mod_dir, out_zip=mod_zip, ratio="16:9")
            mod_02 = mod_dir / "02.png"
            _make_img(mod_02, (1920, 1080), (255, 220, 0))  # 手工覆盖为黄色
            sha_mod_02 = hashlib.sha256(mod_02.read_bytes()).hexdigest()
            res_mod = export_images.export_deck_images(
                deck_dir=deck, inputs=[deck / "assets/reference/s1.png"], out_dir=mod_dir, out_zip=mod_zip, ratio="16:9"
            )
            self.assertTrue(mod_02.is_file(), "手工修改后的 02.png 被误删")
            self.assertEqual(hashlib.sha256(mod_02.read_bytes()).hexdigest(), sha_mod_02)
            self.assertTrue(res_mod["preserved_files"])
            self.assertTrue(any("手工修改" in w for w in res_mod["warnings"]))

            # ④ 同目录正常减页（未手工修改的旧受管 02.png 应在减页时清理）
            clean_dir = deck / "dist/clean_images"
            clean_zip = deck / "dist/clean_images.zip"
            export_images.export_deck_images(deck_dir=deck, out_dir=clean_dir, out_zip=clean_zip, ratio="16:9")
            self.assertTrue((clean_dir / "02.png").is_file())
            res_shrink = export_images.export_deck_images(
                deck_dir=deck, inputs=[deck / "assets/reference/s1.png"], out_dir=clean_dir, out_zip=clean_zip, ratio="16:9"
            )
            self.assertFalse((clean_dir / "02.png").exists(), "未手工修改的旧受管 02.png 应在减页时清理")
            self.assertEqual(res_shrink["preserved_files"], [])
            self.assertTrue(manual_99.is_file())

    # --- 2. 双预览与成品统一原子事务（含只读 review.html 与二次故障保留备份） ---
    def test_02_atomic_commit_covers_both_previews_and_keeps_backup_on_double_fault(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            entry = deck / "web/index.html"
            entry.write_text("<!doctype html><html><head></head><body>阶段二正文</body></html>", encoding="utf-8")
            meta = {"title": "原子预览校验", "canvas": [1920, 1080], "slides": [{"title": "封面"}]}
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

            stage_label = {"v": "阶段二正文"}

            def _fake_compile(_src: Path, out: Path, **_kw) -> dict:
                prs = _build_morph_deck(1, [[(f"原子预览 · {stage_label['v']}", 34, 180)]])
                prs.save(out)
                return {"ok": True}

            with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                build.main(["export", str(deck)])

            all_7 = [
                deck / "dist/deck.pptx",
                deck / "dist/deck.html",
                deck / "dist/deck.pptx.yf.json",
                deck / "dist/.yf-latest-pptx.json",
                deck / "web/.yf-preview.html",
                deck / "review.html",
            ]
            v2_hashes = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in all_7}

            # 2A. 真实将 review.html 设为只读 → 第三阶段导出报错退出，所有 dist 成品与两份预览 100% 停留在阶段二
            stage_label["v"] = "阶段三正文"
            entry.write_text("<!doctype html><html><head></head><body>阶段三正文</body></html>", encoding="utf-8")
            review_file = deck / "review.html"
            os.chmod(review_file, stat.S_IREAD)
            try:
                with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                    with self.assertRaises(PermissionError):
                        build.main(["export", str(deck)])
                for p in all_7:
                    self.assertEqual(
                        hashlib.sha256(p.read_bytes()).hexdigest(), v2_hashes[p.name], f"只读失败后 {p.name} 未回滚"
                    )
            finally:
                os.chmod(review_file, stat.S_IWRITE | stat.S_IREAD)

            # 2B. 模拟二次写入故障（第 2 个替换失败 + 第 1 个恢复 copy2 也失败）→ 备份目录必须保留且含 recovery-manifest.json
            src_a = deck / "dist/src_a.tmp"
            src_b = deck / "dist/src_b.tmp"
            dst_a = deck / "dist/target_a.txt"
            dst_b = deck / "dist/target_b.txt"
            dst_a.write_text("OLD-A", encoding="utf-8")
            dst_b.write_text("OLD-B", encoding="utf-8")
            src_a.write_text("NEW-A", encoding="utf-8")
            src_b.write_text("NEW-B", encoding="utf-8")

            real_replace = Path.replace
            real_copy2 = shutil.copy2

            def _fail_second_replace(self_p: Path, target: Path):
                if target == dst_b:
                    raise PermissionError("模拟第二次替换失败")
                return real_replace(self_p, target)

            def _fail_restore_copy(src: Path, dst: Path, *a, **kw):
                if Path(dst) == dst_a:
                    raise OSError("模拟恢复写入失败")
                return real_copy2(src, dst, *a, **kw)

            with (
                patch.object(Path, "replace", _fail_second_replace),
                patch("shutil.copy2", side_effect=_fail_restore_copy),
            ):
                with self.assertRaises(RuntimeError) as ctx_rb:
                    build._atomic_commit_files(deck / "dist", [(src_a, dst_a), (src_b, dst_b)], [])
            err_msg = str(ctx_rb.exception)
            self.assertIn("回滚失败", err_msg)
            self.assertIn("原始备份已完整保留于", err_msg)
            bak_dirs = list((deck / "dist").glob("yf-backup-*"))
            self.assertEqual(len(bak_dirs), 1, "二次故障后不应清理备份目录")
            self.assertTrue((bak_dirs[0] / "recovery-manifest.json").is_file())

    # --- 3. 交换两页顺序后，旧 ZIP 立即失效；重导按新顺序打包并恢复下载 ---
    def test_03_reordering_slides_invalidates_old_zip_and_reexport_matches_new_order(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>调页测试</body></html>", encoding="utf-8")
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (230, 20, 20))  # 红
            _make_img(deck / "assets/reference/s2.png", (1920, 1080), (20, 40, 230))  # 蓝
            meta_path = deck / "yf-deck.json"
            meta = {
                "title": "调页顺序验证",
                "ratio": "16:9",
                "slides": [
                    {"title": "红页", "reference": "assets/reference/s1.png"},
                    {"title": "蓝页", "reference": "assets/reference/s2.png"},
                ],
            }
            meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "dist/images.zip")

            # 仅交换 yf-deck.json 中两页顺序（文件与内容不变）
            meta["slides"] = list(reversed(meta["slides"]))
            meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            build.main(["preview", str(deck)])
            m_swapped = _preview_data(deck)
            self.assertEqual(m_swapped["images"], "", "调页后仍展示旧顺序 ZIP")
            self.assertIn("组图", m_swapped["exportNotice"])

            # 重新导出组图 → 校验 ZIP 内 01.png 为蓝、02.png 为红，且 preview 恢复显示链接
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            with zipfile.ZipFile(deck / "dist/images.zip") as zf:
                im1 = Image.open(BytesIO(zf.read("01.png"))).convert("RGB")
                im2 = Image.open(BytesIO(zf.read("02.png"))).convert("RGB")
                r1, _g1, b1 = im1.getpixel((10, 10))
                r2, _g2, b2 = im2.getpixel((10, 10))
                self.assertGreater(b1, r1, f"01.png 应为蓝色，实得 {(r1, _g1, b1)}")
                self.assertGreater(r2, b2, f"02.png 应为红色，实得 {(r2, _g2, b2)}")
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "dist/images.zip")

    # --- 4. 尾页严格校验类型、必填字段，以及单页/深色答辩统一拦截 ---
    def test_04_finale_validates_types_required_fields_and_single_slide_rules(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp)
            (deck_dir / "web").mkdir()
            (deck_dir / "web/theme.json").write_text('{"palette":"ink-studio"}', encoding="utf-8")

            # 4A. 混入纯文本噪声项 → 必须报错，绝不静默跳过
            prs_noise = _build_morph_deck(1, [[]])
            with self.assertRaises(ValueError) as ctx_n:
                apply_deck_motion_layers(prs_noise, {
                    "title": "预算评审",
                    "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{
                        "type": "decision_finale",
                        "headline": "拍板结论",
                        "actions": [
                            {"action": "批准预算", "owner": "财务", "due": "周五"},
                            "复测噪声",
                            {"action": "冻结需求", "owner": "产品", "due": "周三"},
                        ],
                    }]}],
                }, deck_dir)
            self.assertIn("第 2 条", str(ctx_n.exception))

            # 4B. 仅填 owner/due 缺少必填 action → 报错
            prs_no_act = _build_morph_deck(1, [[]])
            with self.assertRaises(ValueError) as ctx_a:
                apply_deck_motion_layers(prs_no_act, {
                    "title": "预算评审",
                    "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{
                        "type": "decision_finale",
                        "headline": "拍板结论",
                        "actions": [{"owner": "平台组", "due": "下周二"}],
                    }]}],
                }, deck_dir)
            self.assertIn("action", str(ctx_a.exception))

            # 4C. 答辩锚点只填 label 缺 value → 报错
            prs_no_val = _build_morph_deck(1, [[]], bg="151311")
            with self.assertRaises(ValueError) as ctx_v:
                apply_deck_motion_layers(prs_no_val, {
                    "title": "硕士毕业论文答辩",
                    "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{
                        "type": "defense_finale",
                        "line1": "立足工程",
                        "line2": "实测交付",
                        "anchors": [{"label": "实测时间"}],
                    }]}],
                }, deck_dir)
            self.assertIn("value", str(ctx_v.exception))

            # 4D. 单页决策稿无行动时：不重复摘要且严格验收直接拦截
            prs_s1 = _build_morph_deck(1, [[]])
            apply_deck_motion_layers(prs_s1, {
                "title": "单页决策",
                "canvas": [1920, 1080],
                "slides": [{"title": "尾页", "motion_layers": [{
                    "type": "decision_finale",
                    "headline": "建议批准方案",
                    "summary": "唯一结论摘要文本",
                    "actions": [],
                }]}],
            }, deck_dir)
            p_s1 = deck_dir / "single_dec.pptx"
            prs_s1.save(p_s1)
            all_txt = "\n".join(sh.text for sh in Presentation(p_s1).slides[0].shapes if sh.has_text_frame)
            self.assertEqual(all_txt.count("唯一结论摘要文本"), 1, "单页空行动决策稿不应重复摘要")
            rep_s1 = verify_first_draft.audit(p_s1, strict_aesthetic=True)
            self.assertFalse(rep_s1["ok"])
            self.assertIn("finale-scene-mismatch", rep_s1["rule_tiers"]["blocking"])

            # 4E. 深色底答辩稿空 anchors → 单页及多页严格验收均阻断
            prs_def_empty = _build_morph_deck(1, [[]], bg="151311")
            apply_deck_motion_layers(prs_def_empty, {
                "title": "硕士毕业论文答辩",
                "canvas": [1920, 1080],
                "slides": [{"title": "尾页", "motion_layers": [{
                    "type": "defense_finale",
                    "line1": "立足工程",
                    "line2": "实测交付",
                    "anchors": [],
                }]}],
            }, deck_dir)
            p_de = deck_dir / "empty_def.pptx"
            prs_def_empty.save(p_de)
            rep_de = verify_first_draft.audit(p_de, strict_aesthetic=True)
            self.assertFalse(rep_de["ok"])
            self.assertIn("finale-scene-mismatch", rep_de["rule_tiers"]["blocking"])

    # --- 5. 同名 images.pptx 与 images.zip 两种导出顺序均和平共存 ---
    def test_05_same_stem_images_pptx_and_images_zip_coexist_in_both_orders(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>同名共存</body></html>", encoding="utf-8")
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (180, 60, 60))
            meta = {"title": "同名回执共存", "ratio": "16:9", "canvas": [1920, 1080], "slides": [{"title": "封面"}]}
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

            def _fake_compile(_src: Path, out: Path, **_kw) -> dict:
                prs = _build_morph_deck(1, [[("同名共存测试 2027", 34, 180)]])
                prs.save(out)
                return {"ok": True}

            # 顺序 A：先导 images.zip，再导 images.pptx
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            with patch("html_to_pptx.compile_html_to_pptx", side_effect=_fake_compile):
                build.main(["export", str(deck), "--out-name", "images.pptx"])
            m_a = _preview_data(deck)
            self.assertEqual(m_a["images"], "dist/images.zip")
            self.assertEqual(m_a["pptx"], "dist/images.pptx")
            self.assertTrue((deck / "dist/images.zip.yf.json").is_file())
            self.assertTrue((deck / "dist/images.pptx.yf.json").is_file())

            # 顺序 B：再导一次 images.zip → 两者仍同时存在
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            build.main(["preview", str(deck)])
            m_b = _preview_data(deck)
            self.assertEqual(m_b["images"], "dist/images.zip")
            self.assertEqual(m_b["pptx"], "dist/images.pptx")

    # --- 6. 2560x720 超宽图与 320x180 极小全屏图不再误判高清 ---
    def test_06_ultrawide_crop_and_tiny_320px_fullbleed_report_true_low_resolution(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp)
            (deck_dir / "web").mkdir()
            (deck_dir / "web/theme.json").write_text('{"palette":"ink-studio"}', encoding="utf-8")

            # 6A. 2560x720 超宽图铺满 16:9 → 有效宽仅 1280，绝不可放大至 2560 或标 2k+
            wide_img = deck_dir / "assets/media/wide.jpg"
            _make_img(wide_img, (2560, 720), (30, 50, 80))
            prs_w = _build_morph_deck(1, [[("超宽图铺满实测 2027", 34, 200)]], bg="151311")
            apply_deck_motion_layers(prs_w, {
                "title": "超宽图校验",
                "canvas": [1920, 1080],
                "slides": [{"title": "页1", "motion_layers": [{"type": "parallax_frame", "image": "assets/media/wide.jpg", "state": "full"}]}],
            }, deck_dir)
            out_w = deck_dir / "wide.pptx"
            prs_w.save(out_w)
            rep_w = verify_first_draft.audit(out_w)
            ar_w = rep_w["quality"]["asset_resolution"]
            self.assertEqual(ar_w["fullbleed_images_checked"], 1)
            self.assertEqual(ar_w["min_source_width_px"], 1280)
            self.assertEqual(ar_w["min_embedded_width_px"], 1280)
            self.assertEqual(ar_w["tier"], "below-1080p")
            self.assertFalse(ar_w["meets_1080p"])
            self.assertFalse(rep_w["quality"]["hi_res_2k_ready"])

            # 6B. 320x180 极小全屏图 → 取消 <400px 过滤，必须计为全屏图并判为 below-1080p
            prs_t = _build_morph_deck(1, [[("极小图校验 2027", 34, 200)]])
            buf = BytesIO()
            Image.new("RGB", (320, 180), (245, 245, 247)).save(buf, format="PNG")
            buf.seek(0)
            prs_t.slides[0].shapes.add_picture(buf, 0, 0, prs_t.slide_width, prs_t.slide_height)
            out_t = deck_dir / "tiny.pptx"
            prs_t.save(out_t)
            rep_t = verify_first_draft.audit(out_t)
            ar_t = rep_t["quality"]["asset_resolution"]
            self.assertEqual(ar_t["fullbleed_images_checked"], 1)
            self.assertEqual(ar_t["min_fullbleed_width_px"], 320)
            self.assertEqual(ar_t["tier"], "below-1080p")
            self.assertFalse(ar_t["meets_1080p"])
            self.assertFalse(rep_t["quality"]["hi_res_2k_ready"])

    # --- 7. 继承字号、7字短正文、英文致谢与 2-3 页短预算稿均精准拦截 ---
    def test_07_inherited_font_short_body_english_thank_you_and_short_business_deck(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 7A. 页面中央 7 字 12pt 短正文「验证供电稳定性」必须拦截
            prs_short = _build_morph_deck(1, [[("主标题 2027", 34, 160), ("验证供电稳定性", 12.0, 420)]])
            p_short = Path(tmp) / "short_body.pptx"
            prs_short.save(p_short)
            rep_s = verify_first_draft.audit(p_short, strict_aesthetic=True)
            self.assertFalse(rep_s["ok"])
            self.assertIn("small-body-font", rep_s["rule_tiers"]["blocking"])

            # 7B. 段落设置 12pt、run 继承不显式设字号（顶层与组合内各测一遍）→ 均拦截
            for grouped in (False, True):
                prs_inh = _build_morph_deck(1, [[("继承字号测试 2027", 34, 160)]])
                sl = prs_inh.slides[0]
                if not grouped:
                    tb = sl.shapes.add_textbox(px(120), px(380), px(960), px(120))
                else:
                    grp = sl.shapes.add_group_shape()
                    tb = grp.shapes.add_textbox(px(120), px(380), px(960), px(120))
                p = tb.text_frame.paragraphs[0]
                p.font.size = Pt(12)  # 仅在段落级设置，run 继承
                r = p.add_run()
                r.text = "这是一段通过段落默认样式继承十二磅字号的正文内容。"
                out_i = Path(tmp) / f"inh_{int(grouped)}.pptx"
                prs_inh.save(out_i)
                rep_i = verify_first_draft.audit(out_i, strict_aesthetic=True)
                self.assertFalse(rep_i["ok"], f"grouped={grouped} 继承 12pt 未拦截")
                self.assertIn("small-body-font", rep_i["rule_tiers"]["blocking"])

            # 7C. 2/3/4 页稿末页单独英文「Thank you for listening!」均必须拦截
            for n_pages in (2, 3, 4):
                pages = [[("系统设计分享", 34, 180), ("吞吐提升 2.1 倍，稳定性 99.9%。", 16, 320)]]
                for k in range(2, n_pages):
                    pages.append([(f"章节 {k}", 32, 180), ("实测平均耗时下降 42%。", 16, 320)])
                pages.append([("Thank you for listening!", 40, 380)])
                prs_en = _build_morph_deck(n_pages, pages)
                out_en = Path(tmp) / f"en_ty_{n_pages}.pptx"
                prs_en.save(out_en)
                rep_en = verify_first_draft.audit(out_en, strict_aesthetic=True)
                self.assertFalse(rep_en["ok"], f"{n_pages} 页英文致谢未拦截")
                self.assertIn("generic-thank-you-finale", rep_en["rule_tiers"]["blocking"])

            # 7D. 2 页与 3 页短预算汇报末页写泛泛口号亦统一拦截
            for n_pages in (2, 3):
                pages = [[("Q3 研发预算立项评审", 34, 180), ("申请预算 280 万元扩容推理集群。", 16, 320)]]
                if n_pages == 3:
                    pages.append([("投入产出测算", 32, 180), ("预计 8 个月收回成本。", 16, 320)])
                pages.append([("让每一次投入都值得", 34, 340)])
                prs_sb = _build_morph_deck(n_pages, pages)
                out_sb = Path(tmp) / f"short_biz_{n_pages}.pptx"
                prs_sb.save(out_sb)
                rep_sb = verify_first_draft.audit(out_sb, strict_aesthetic=True)
                self.assertFalse(rep_sb["ok"], f"{n_pages} 页预算汇报抒情尾页未拦截")
                self.assertIn("finale-scene-mismatch", rep_sb["rule_tiers"]["blocking"])

    # --- 8. python -S 纯标准库环境导出带组图历史的 --html-only 项目 ---
    def test_08_stdlib_only_python_S_html_export_succeeds_with_images_zip_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>纯标准库导出</body></html>", encoding="utf-8")
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (160, 80, 40))
            meta = {"title": "纯标准库验证", "ratio": "16:9", "slides": [{"title": "页1"}]}
            (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")

            # 使用 python -S（屏蔽 site-packages 与 PIL）真实运行 CLI 导出 --html-only
            proc = subprocess.run(
                [sys.executable, "-S", "-X", "utf8", str(REPO / "scripts/build.py"), "export", str(deck), "--html-only"],
                capture_output=True, encoding="utf-8", timeout=20,
            )
            self.assertEqual(proc.returncode, 0, f"python -S 失败: {proc.stderr}\n{proc.stdout}")
            model = _preview_data(deck)
            self.assertEqual(model["html"], "dist/deck.html")
            self.assertEqual(model["images"], "dist/images.zip")

    # --- 9. run_all 完整解析 Node skipped/cancelled/todo 并在 --release-gate 下阻断 ---
    def test_09_run_all_catches_node_skipped_tests_and_blocks_release_gate(self) -> None:
        node_exe = shutil.which("node")
        if not node_exe:
            self.skipTest("需要 node 才能验证 Node 跳过项计数")
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            mjs = tmp_dir / "dsh_plugin.test.mjs"
            mjs.write_text(
                "import test from 'node:test';\n"
                "import assert from 'node:assert/strict';\n"
                "test('pass_case', () => { assert.equal(1, 1); });\n"
                "test('skip_case', { skip: true }, () => { assert.equal(1, 2); });\n",
                encoding="utf-8",
            )
            res = run_all._run_job("dsh_plugin.test.mjs", [node_exe, "--test", str(mjs)], tmp_dir)
            self.assertTrue(res["ok"])
            self.assertTrue(res["parsed_count"])
            self.assertEqual(res["ran"], 2)
            self.assertEqual(res["skipped"], 1)

            # 完整发布门禁遇到该含跳过副本必须返回 1
            with (
                patch.object(run_all, "TESTS_DIR", tmp_dir),
                patch.object(run_all, "REQUIRED_TEST_GROUPS", ("dsh_plugin.test.mjs",)),
                patch.object(run_all, "_probe_modules", return_value={"playwright", "cv2", "scipy", "pymupdf"}),
                patch.object(run_all, "_probe_binary", return_value="fake-ffmpeg"),
            ):
                proc = call_main(run_all.main, ["--json", "--release-gate"])
                self.assertEqual(proc.returncode, 1)
                data = json.loads(proc.stdout)
                self.assertFalse(data["ok"])
                self.assertFalse(data["release_gate_passed"])
                self.assertEqual(data["total_skipped"], 1)
                self.assertEqual(data["skipped_jobs"], [{"label": "dsh_plugin.test.mjs", "skipped": 1}])


if __name__ == "__main__":
    unittest.main()
