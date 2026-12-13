"""v2.10.0 全量复审回归测试：逐条覆盖 8 组问题（补零多页组图/缺页歧义、同名手工图保护、尾页原始类型/自定义前缀/逐行匹配、独立 preview 回滚与重复导出 htmlShot、--inputs 改画幅、python -S 主题保真、页内裁切与放大分辨率、表格单元格 14pt 检查）。"""
from __future__ import annotations

import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import re
import stat
import subprocess
import sys
import tempfile
import time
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


class V2100ReviewFixesTests(unittest.TestCase):
    # --- 1. 补零两位数编号 10-12 页完整导出，且缺页/显式缺失/歧义/增页均严格拦截并隐藏旧包 ---
    def test_01_padded_10_to_12_pages_complete_and_missing_or_ambiguous_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>多页测试</body></html>", encoding="utf-8")

            # 1A. 9 页增至 10 页、再增至 12 页（两位数 s01..s12，清单仅写标题），像素 R 通道编码原始页号
            for total in (9, 10, 12):
                for idx in range(1, total + 1):
                    _make_img(deck / f"assets/reference/s{idx:02d}.png", (1920, 1080), (idx * 15, 60, 120))
                meta = {"title": f"{total}页项目", "ratio": "16:9", "slides": [{"title": f"第{i}页"} for i in range(1, total + 1)]}
                (deck / "yf-deck.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

                res = export_images.export_deck_images(deck_dir=deck, ratio="16:9")
                self.assertEqual(res["count"], total)
                with zipfile.ZipFile(deck / "dist/images.zip") as zf:
                    self.assertEqual(len(zf.namelist()), total)
                    decoded = [
                        Image.open(BytesIO(zf.read(f"{i:02d}.png"))).convert("RGB").getpixel((5, 5))[0] // 15
                        for i in range(1, total + 1)
                    ]
                    self.assertEqual(decoded, list(range(1, total + 1)))
                build.main(["preview", str(deck)])
                model = _preview_data(deck)
                self.assertEqual(model["images"], "dist/images.zip")
                self.assertTrue(all(s["reference"] for s in model["slides"]))

            # 1B. 移走第 2 张图 → 导出报错不覆盖原 12 页 ZIP，预览隐藏旧 ZIP
            orig_zip_sha = hashlib.sha256((deck / "dist/images.zip").read_bytes()).hexdigest()
            (deck / "assets/reference/s02.png").unlink()
            with self.assertRaises(ValueError) as ctx_miss:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("第 2 页", str(ctx_miss.exception))
            self.assertEqual(hashlib.sha256((deck / "dist/images.zip").read_bytes()).hexdigest(), orig_zip_sha)
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "")

            # 1C. 显式指定 approved.png 缺失但目录存在旧 s02.png → 绝不回退偷用，预览与导出口径一致
            _make_img(deck / "assets/reference/s02.png", (1920, 1080), (30, 60, 120))
            meta_exp = {
                "title": "显式缺失校验",
                "ratio": "16:9",
                "slides": [
                    {"title": "页1"},
                    {"title": "页2", "reference": "assets/reference/approved.png"},
                ],
            }
            (deck / "yf-deck.json").write_text(json.dumps(meta_exp, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError) as ctx_exp:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("approved.png", str(ctx_exp.exception))
            build.main(["preview", str(deck)])
            m_exp = _preview_data(deck)
            self.assertEqual(m_exp["slides"][1]["reference"], "")
            self.assertEqual(m_exp["images"], "")

            # 1D. 同页号歧义（s1.png 与 s01.png 并存）→ 报错中止
            _make_img(deck / "assets/reference/s1.png", (1920, 1080), (200, 10, 10))
            (deck / "yf-deck.json").write_text(
                json.dumps({"title": "歧义校验", "ratio": "16:9", "slides": [{"title": "页1"}]}, ensure_ascii=False),
                encoding="utf-8",
            )
            with self.assertRaises(ValueError) as ctx_amb:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("歧义", str(ctx_amb.exception))

        # 1E. 单页稿导出 ZIP 后新增第 2 页无配图 → 隐藏原单页 ZIP
        with tempfile.TemporaryDirectory() as tmp2:
            d2 = Path(tmp2)
            (d2 / "web").mkdir()
            (d2 / "web/index.html").write_text("<!doctype html><html><head></head><body>单页扩页</body></html>", encoding="utf-8")
            _make_img(d2 / "assets/reference/s1.png", (1920, 1080), (100, 50, 200))
            (d2 / "yf-deck.json").write_text(
                json.dumps({"title": "单页", "ratio": "16:9", "slides": [{"title": "页1"}]}, ensure_ascii=False),
                encoding="utf-8",
            )
            export_images.export_deck_images(deck_dir=d2, ratio="16:9")
            build.main(["preview", str(d2)])
            self.assertEqual(_preview_data(d2)["images"], "dist/images.zip")

            (d2 / "yf-deck.json").write_text(
                json.dumps({"title": "两页", "ratio": "16:9", "slides": [{"title": "页1"}, {"title": "页2"}]}, ensure_ascii=False),
                encoding="utf-8",
            )
            build.main(["preview", str(d2)])
            self.assertEqual(_preview_data(d2)["images"], "")

    # --- 2. 写入前保护与本轮目标同名的手工图片及减页保留后重扩页的旧图 ---
    def test_02_protects_same_name_manual_and_modified_images_from_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            for i in range(1, 4):
                _make_img(deck / f"assets/reference/s{i}.png", (1920, 1080), (50 * i, 80, 140))

            # 2A. 首次导出前在 dist/images 放手工 01.png → 拒绝覆盖且哈希不变
            manual_01 = deck / "dist/images/01.png"
            _make_img(manual_01, (1920, 1080), (250, 250, 10))
            sha_m01 = hashlib.sha256(manual_01.read_bytes()).hexdigest()
            with self.assertRaises(ValueError) as ctx_m1:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("01.png", str(ctx_m1.exception))
            self.assertEqual(hashlib.sha256(manual_01.read_bytes()).hexdigest(), sha_m01)

            # 移走手工图后正常首次导出 3 页，再正常重导未改动文件应顺利成功
            manual_01.unlink()
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")

            # 2B. 修改导出后的 01.png 再同页数导出 → 拒绝覆盖且内容完好
            _make_img(manual_01, (1920, 1080), (10, 240, 240))
            sha_ed01 = hashlib.sha256(manual_01.read_bytes()).hexdigest()
            with self.assertRaises(ValueError) as ctx_ed1:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("01.png", str(ctx_ed1.exception))
            self.assertEqual(hashlib.sha256(manual_01.read_bytes()).hexdigest(), sha_ed01)

            # 2C. 3 页 → 手工改 03.png → 减至 1 页保留 03.png → 恢复 3 页时绝不可静默覆盖刚才保留的 03.png
            manual_01.unlink()
            (deck / "dist/images.zip").unlink()
            (deck / "dist/images.zip.yf.json").unlink()
            for f in list((deck / "dist/images").glob("*.png")):
                f.unlink()
            export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            mod_03 = deck / "dist/images/03.png"
            _make_img(mod_03, (1920, 1080), (255, 128, 0))
            sha_mod03 = hashlib.sha256(mod_03.read_bytes()).hexdigest()
            res_1 = export_images.export_deck_images(
                deck_dir=deck, inputs=[deck / "assets/reference/s1.png"], ratio="16:9"
            )
            self.assertTrue(mod_03.is_file())
            self.assertFalse((deck / "dist/images/02.png").exists())
            self.assertTrue(res_1["preserved_files"])

            with self.assertRaises(ValueError) as ctx_re3:
                export_images.export_deck_images(deck_dir=deck, ratio="16:9")
            self.assertIn("03.png", str(ctx_re3.exception))
            self.assertEqual(hashlib.sha256(mod_03.read_bytes()).hexdigest(), sha_mod03)

    # --- 3. 尾页拒绝空容器转字符串、防自定义 prefix 绕过、逐行校验动作文本 ---
    def test_03_finale_rejects_containers_custom_prefix_bypass_and_partial_blank_row(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck_dir = Path(tmp)
            (deck_dir / "web").mkdir()
            (deck_dir / "web/theme.json").write_text('{"palette":"apple-keynote"}', encoding="utf-8")

            # 3A. action=[] 与答辩 value=[] 均直接报错（绝不转成 "[]"）
            with self.assertRaises(ValueError):
                apply_deck_motion_layers(_build_morph_deck(1, [[]]), {
                    "title": "预算评审", "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{
                        "type": "decision_finale", "headline": "结论",
                        "actions": [{"action": [], "owner": "平台组", "due": "周五"}],
                    }]}],
                }, deck_dir)
            with self.assertRaises(ValueError):
                apply_deck_motion_layers(_build_morph_deck(1, [[]], bg="151311"), {
                    "title": "论文答辩", "canvas": [1920, 1080],
                    "slides": [{"title": "尾页", "motion_layers": [{
                        "type": "defense_finale", "line1": "实证", "line2": "交付",
                        "anchors": [{"value": [], "label": "指标"}],
                    }]}],
                }, deck_dir)

            # 3B. 自定义 prefix + 空行动 → 严格验收同样拦截
            prs_pfx = _build_morph_deck(1, [[]])
            apply_deck_motion_layers(prs_pfx, {
                "title": "预算评审", "canvas": [1920, 1080],
                "slides": [{"title": "尾页", "motion_layers": [{
                    "type": "decision_finale", "prefix": "!!custom-", "headline": "结论", "actions": [],
                }]}],
            }, deck_dir)
            p_pfx = deck_dir / "custom_prefix_empty.pptx"
            prs_pfx.save(p_pfx)
            rep_pfx = verify_first_draft.audit(p_pfx, strict_aesthetic=True)
            self.assertFalse(rep_pfx["ok"], "自定义前缀空决策尾页不应绕过严格验收")
            self.assertIn("finale-scene-mismatch", rep_pfx["rule_tiers"]["blocking"])

            # 3C. 两条行动生成后仅清空第 2 条动作、保留其负责人/节点 → 逐行匹配必须拦截
            prs_row = _build_morph_deck(1, [[]])
            apply_deck_motion_layers(prs_row, {
                "title": "预算评审", "canvas": [1920, 1080],
                "slides": [{"title": "尾页", "motion_layers": [{
                    "type": "decision_finale", "prefix": "!!biz-", "headline": "结论",
                    "actions": [
                        {"action": "签批算力采购合同", "owner": "财务部", "due": "本周五"},
                        {"action": "冻结集群验收指标", "owner": "平台组", "due": "下周二"},
                    ],
                }]}],
            }, deck_dir)
            # 模拟存量稿中第 2 条动作被清空但负责人和节点仍在
            for sh in prs_row.slides[0].shapes:
                if sh.name == "!!biz-act-1":
                    sh.text_frame.text = ""
            p_row = deck_dir / "partial_blank_row.pptx"
            prs_row.save(p_row)
            rep_row = verify_first_draft.audit(p_row, strict_aesthetic=True)
            self.assertFalse(rep_row["ok"], "仅清空第二行动作保留负责人时必须拦截")
            self.assertIn("finale-scene-mismatch", rep_row["rule_tiers"]["blocking"])

    # --- 4. 独立 preview 只读回滚 + 重复 --html-only 导出不清空 htmlShot ---
    def test_04_standalone_preview_atomic_rollback_and_repeat_export_keeps_htmlshot(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            entry = deck / "web/index.html"
            entry.write_text("<!doctype html><html><head></head><body>版本一</body></html>", encoding="utf-8")
            meta_path = deck / "yf-deck.json"
            meta_path.write_text(json.dumps({"title": "旧标题", "slides": [{"title": "页1"}]}, ensure_ascii=False), encoding="utf-8")
            build.main(["export", str(deck), "--html-only"])

            # 准备有效 htmlShot（晚于 web/.yf-preview.html）
            shot = deck / "verify/shots/html-s1.png"
            _make_img(shot, (640, 360), (40, 120, 200))
            time.sleep(0.03)
            shot.write_bytes(shot.read_bytes())

            # 4A. 内容不变时重复执行 export --html-only → htmlShot 必须保持存在，不得清空
            write = Path.write_bytes

            def check_write(path, data):
                self.assertNotEqual(path.name, ".yf-preview.html")
                return write(path, data)

            with patch.object(Path, "write_bytes", check_write):
                build.main(["export", str(deck), "--html-only"])
                build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["slides"][0]["htmlShot"], "verify/shots/html-s1.png")

            # 4B. 独立 preview 刷新时将 review.html 设为只读 → 报错退出且 web/.yf-preview.html 回滚为版本一
            prev_file = deck / "web/.yf-preview.html"
            rev_file = deck / "review.html"
            h_prev_v1 = hashlib.sha256(prev_file.read_bytes()).hexdigest()
            h_rev_v1 = hashlib.sha256(rev_file.read_bytes()).hexdigest()

            entry.write_text("<!doctype html><html><head></head><body>版本二新内容</body></html>", encoding="utf-8")
            meta_path.write_text(json.dumps({"title": "新标题", "slides": [{"title": "页1"}]}, ensure_ascii=False), encoding="utf-8")
            os.chmod(rev_file, stat.S_IREAD)
            try:
                with self.assertRaises(PermissionError):
                    build.main(["preview", str(deck)])
                self.assertEqual(hashlib.sha256(prev_file.read_bytes()).hexdigest(), h_prev_v1, "preview 失败后 .yf-preview.html 未回滚")
                self.assertEqual(hashlib.sha256(rev_file.read_bytes()).hexdigest(), h_rev_v1)
            finally:
                os.chmod(rev_file, stat.S_IWRITE | stat.S_IREAD)

    # --- 5. 自选 --inputs 图片更换画幅后立即隐藏旧 ZIP ---
    def test_05_explicit_inputs_zip_invalidated_after_ratio_change(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            (deck / "web").mkdir()
            (deck / "web/index.html").write_text("<!doctype html><html><head></head><body>画幅测试</body></html>", encoding="utf-8")
            custom_img = deck / "assets/custom/cover.png"
            _make_img(custom_img, (1920, 1080), (90, 140, 210))
            meta_path = deck / "yf-deck.json"
            meta_path.write_text(json.dumps({"title": "自选图", "ratio": "16:9", "slides": [{"title": "页1"}]}, ensure_ascii=False), encoding="utf-8")

            export_images.export_deck_images(deck_dir=deck, inputs=[custom_img], ratio="16:9")
            build.main(["preview", str(deck)])
            self.assertEqual(_preview_data(deck)["images"], "dist/images.zip")

            # 画幅从 16:9 改为 3:4 → 必须隐藏旧横屏 ZIP（同时保留旧文件）
            meta_path.write_text(json.dumps({"title": "自选图", "ratio": "3:4", "slides": [{"title": "页1"}]}, ensure_ascii=False), encoding="utf-8")
            build.main(["preview", str(deck)])
            model = _preview_data(deck)
            self.assertEqual(model["images"], "")
            self.assertIn("组图", model["exportNotice"])
            self.assertTrue((deck / "dist/images.zip").is_file())

    # --- 6. python -S 纯标准库导出网页保持 ink-studio / apple-keynote 主题与完整环境一致 ---
    def test_06_python_S_stdlib_html_export_preserves_declared_themes(self) -> None:
        for pal_name, expected_bg in (("ink-studio", "#151311"), ("apple-keynote", "#F5F5F7")):
            with self.subTest(palette=pal_name), tempfile.TemporaryDirectory() as tmp:
                deck = Path(tmp)
                slides_dir = deck / "web/slides"
                slides_dir.mkdir(parents=True)
                (deck / "yf-deck.json").write_text(
                    json.dumps({"title": f"主题测试-{pal_name}", "ratio": "16:9", "slides": [{"title": "首页"}]}, ensure_ascii=False),
                    encoding="utf-8",
                )
                (deck / "web/theme.json").write_text(json.dumps({"palette": pal_name}), encoding="utf-8")
                (slides_dir / "s01.html").write_text("<main><h1>主题保真检验</h1></main>", encoding="utf-8")

                # 完整环境导出
                proc_full = subprocess.run(
                    [sys.executable, "-X", "utf8", str(REPO / "scripts/build.py"), "export", str(deck), "--html-only"],
                    capture_output=True, encoding="utf-8", timeout=20,
                )
                self.assertEqual(proc_full.returncode, 0, proc_full.stderr)
                full_html = (deck / "dist/deck.html").read_text(encoding="utf-8")
                full_sha = hashlib.sha256(full_html.encode("utf-8")).hexdigest()
                self.assertIn(expected_bg.lower(), full_html.lower())

                # 纯标准库 python -S 导出 → 必须退出 0 且输出与完整环境逐字节一致
                proc_s = subprocess.run(
                    [sys.executable, "-S", "-X", "utf8", str(REPO / "scripts/build.py"), "export", str(deck), "--html-only"],
                    capture_output=True, encoding="utf-8", timeout=20,
                )
                self.assertEqual(proc_s.returncode, 0, f"python -S 失败: {proc_s.stderr}")
                s_html = (deck / "dist/deck.html").read_text(encoding="utf-8")
                self.assertEqual(hashlib.sha256(s_html.encode("utf-8")).hexdigest(), full_sha)

        # 显式指定无效主题名必须报错，不静默回退
        with tempfile.TemporaryDirectory() as tmp_bad:
            d_bad = Path(tmp_bad)
            (d_bad / "web/slides").mkdir(parents=True)
            (d_bad / "yf-deck.json").write_text('{"title":"错主题","slides":[{"title":"首页"}]}', encoding="utf-8")
            (d_bad / "web/theme.json").write_text('{"palette":"non-existent-theme"}', encoding="utf-8")
            (d_bad / "web/slides/s01.html").write_text("<main><h1>测试</h1></main>", encoding="utf-8")
            proc_bad = subprocess.run(
                [sys.executable, "-S", "-X", "utf8", str(REPO / "scripts/build.py"), "export", str(d_bad), "--html-only"],
                capture_output=True, encoding="utf-8", timeout=20,
            )
            self.assertNotEqual(proc_bad.returncode, 0)
            self.assertIn("未知的主题色板", proc_bad.stderr)

    # --- 7. PowerPoint 内部四边裁切与 150% 画外放大折算真实可见像素 ---
    def test_07_pptx_internal_crop_and_150pct_zoom_reduce_effective_resolution(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            bg_2k = root / "scene_2k.jpg"
            _make_img(bg_2k, (2560, 1440), (20, 45, 75))

            # 7A. 未裁切 100% 铺满对照 → 2k+
            prs_orig = _build_morph_deck(1, [[("原始 2K 全屏对照", 34, 200)]], bg="151311")
            prs_orig.slides[0].shapes.add_picture(str(bg_2k), 0, 0, prs_orig.slide_width, prs_orig.slide_height)
            p_orig = root / "orig_2k.pptx"
            prs_orig.save(p_orig)
            rep_orig = verify_first_draft.audit(p_orig)
            self.assertEqual(rep_orig["quality"]["asset_resolution"]["tier"], "2k+")
            self.assertTrue(rep_orig["quality"]["hi_res_2k_ready"])

            # 7B. 四边各裁 25% → 有效宽 1280，必须降为 below-1080p
            prs_crop = _build_morph_deck(1, [[("四边各裁 25% 实测", 34, 200)]], bg="151311")
            pic_c = prs_crop.slides[0].shapes.add_picture(str(bg_2k), 0, 0, prs_crop.slide_width, prs_crop.slide_height)
            pic_c.crop_left = pic_c.crop_right = pic_c.crop_top = pic_c.crop_bottom = 0.25
            p_crop = root / "cropped.pptx"
            prs_crop.save(p_crop)
            rep_crop = verify_first_draft.audit(p_crop)
            ar_c = rep_crop["quality"]["asset_resolution"]
            self.assertEqual(ar_c["min_fullbleed_width_px"], 1280)
            self.assertEqual(ar_c["tier"], "below-1080p")
            self.assertFalse(rep_crop["quality"]["hi_res_2k_ready"])

            # 7C. 原生 parallax_pair 150% 居中放大铺满 → 可见宽约 1707，必须降为 below-1080p
            (root / "web").mkdir()
            (root / "web/theme.json").write_text('{"palette":"ink-studio"}', encoding="utf-8")
            prs_zoom = _build_morph_deck(1, [[("150% 视差放大实测", 34, 200)]], bg="151311")
            apply_deck_motion_layers(prs_zoom, {
                "title": "视差放大", "canvas": [1920, 1080],
                "slides": [{"title": "页1", "motion_layers": [{
                    "type": "parallax_pair", "bg_image": bg_2k.name, "bg_scale": 1.50,
                }]}],
            }, root)
            p_zoom = root / "zoom150.pptx"
            prs_zoom.save(p_zoom)
            rep_zoom = verify_first_draft.audit(p_zoom)
            ar_z = rep_zoom["quality"]["asset_resolution"]
            self.assertLessEqual(ar_z["min_fullbleed_width_px"], 1710)
            self.assertEqual(ar_z["tier"], "below-1080p")
            self.assertFalse(rep_zoom["quality"]["hi_res_2k_ready"])

    # --- 8. 原生表格单元格纳入 14pt 正文检查并报告页码及行列 ---
    def test_08_native_table_cells_enforce_14pt_floor_with_row_col_report(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 8A. 表格单元格 10pt 小字（直接 run 与段落继承均测）→ 阻断并精准报告 P1表R2C2
            for inherited in (False, True):
                prs = _build_morph_deck(1, [[("核心数据指标对照 2027", 34, 140)]])
                tbl = prs.slides[0].shapes.add_table(2, 2, px(120), px(340), px(960), px(260)).table
                for r_i, row_vals in enumerate([("指标项", "实测值"), ("吞吐延迟", "180 毫秒稳定达成")]):
                    for c_i, val in enumerate(row_vals):
                        p = tbl.cell(r_i, c_i).text_frame.paragraphs[0]
                        is_small = (r_i == 1 and c_i == 1)
                        if inherited and is_small:
                            p.font.size = Pt(10)
                            r = p.add_run()
                            r.text = val
                        else:
                            r = p.add_run()
                            r.text = val
                            r.font.size = Pt(10 if is_small else 14)
                out_bad = Path(tmp) / f"tbl_bad_{int(inherited)}.pptx"
                prs.save(out_bad)
                rep = verify_first_draft.audit(out_bad, strict_aesthetic=True)
                self.assertFalse(rep["ok"], f"表格 10pt 未拦截 (inherited={inherited})")
                self.assertIn("small-body-font", rep["rule_tiers"]["blocking"])
                self.assertTrue(any("P1表R2C2(10.0pt)" in e for e in rep["errors"]), rep["errors"])

            # 8B. 全部单元格 14pt 对照 → 严格模式通过
            prs_ok = _build_morph_deck(1, [[("核心数据指标对照 2027", 34, 140)]])
            tbl_ok = prs_ok.slides[0].shapes.add_table(2, 2, px(120), px(340), px(960), px(260)).table
            for r_i, row_vals in enumerate([("指标项", "实测值"), ("吞吐延迟", "180 毫秒稳定达成")]):
                for c_i, val in enumerate(row_vals):
                    r = tbl_ok.cell(r_i, c_i).text_frame.paragraphs[0].add_run()
                    r.text = val
                    r.font.size = Pt(14)
            out_ok = Path(tmp) / "tbl_ok.pptx"
            prs_ok.save(out_ok)
            rep_ok = verify_first_draft.audit(out_ok, strict_aesthetic=True)
            self.assertTrue(rep_ok["ok"], rep_ok["errors"])


if __name__ == "__main__":
    unittest.main()
