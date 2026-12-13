"""v2.15.0 设计研究三大优先改动回归测试：改数过时预警、三态计数图、区域背景定位与跨页语义/单位核验。"""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from chart_delivery import chart_snapshot, diff_chart_snapshots, prepare_charts_with_report
from html_to_pptx import _apply_slide_transition
from native_charts import audit_charts, bind_review_sources
from scripts import build
from text_review import analyze_morph_pair_semantics, extract_units
import verify_deck
import verify_first_draft


def _night_meta(east_22=24, *, east_22_state=None, notes="东厅晚十点还有 24 人，最后 1 小时净减 28 人。"):
    series_entry = {"name": "东厅", "values": [84, 52, east_22]}
    if east_22_state is not None:
        series_entry["states"] = [None, None, east_22_state]
    return {
        "title": "闭馆前的一小时",
        "slides": [
            {
                "title": "晚十点东厅还有多少人",
                "notes": notes,
                "charts": [
                    {
                        "id": "seats",
                        "type": "line",
                        "box": [100, 300, 1200, 480],
                        "unit": "人",
                        "categories": ["20 时", "21 时", "22 时"],
                        "series": [series_entry],
                    }
                ],
            }
        ],
    }


def _seat_grid_html(active_count: int, total: int = 100, *, state_attr: str = "", extra_text: str = "") -> str:
    attr = f' data-yf-state="{state_attr}"' if state_attr else ""
    cells = "".join(
        '<i class="seat on"></i>' if i < active_count else '<i class="seat"></i>'
        for i in range(total)
    )
    return f'<div data-yf-count-source="seats:0:2"{attr}>{extra_text}{cells}</div>'


def _solid_slide(prs: Presentation, bg_hex: str = "FFFFFF"):
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(bg_hex)
    return s


def _add_tb(slide, text: str, x: float, y: float, w: float = 360, h: float = 70, *,
            pt: float = 24, color: str = "1D1D1F", name: str | None = None, descr: str | None = None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.size = Pt(pt)
    r.font.color.rgb = RGBColor.from_string(color)
    if name:
        tb.name = name
    if descr:
        tb._element.xpath("./p:nvSpPr/p:cNvPr")[0].set("descr", descr)
    return tb


class V2150DesignAuditTests(unittest.TestCase):
    # --- 优先 1：改数后指出可能过时的计数图、说明与讲稿，并保护未标记原文 ---

    def test_change_24_to_42_flags_stale_count_grid_review_copy_notes_and_keeps_unrelated_24h(self) -> None:
        meta_old = _night_meta(24)
        html_old = (
            '<section class="slide">'
            '<div data-yf-native-chart="seats" style="left:100px;top:300px;width:1200px;height:480px"></div>'
            '<p data-yf-value="seats:0:2">东厅 22 时有 {value} 人</p>'
            + _seat_grid_html(24)
            + '<p data-yf-review-source="seats:0:2">100 个座位，约四分之一还坐着人。</p>'
            '<p class="service">馆外提供 24 小时自助还书服务。</p>'
            '</section>'
        )
        out1, _, rep1 = prepare_charts_with_report(html_old, meta_old)
        self.assertIn("东厅 22 时有 24 人", out1)
        self.assertIn("馆外提供 24 小时自助还书服务。", out1)
        self.assertEqual(rep1["stale_reviews"], [])
        snap1 = rep1["snapshot"]

        # 1. 仅把清单 24 改成 42，座位图仍亮 24 格 -> 计数图直接报错拦截
        meta_new = _night_meta(42)
        with self.assertRaisesRegex(ValueError, "显示 24 项.*清单值 42"):
            prepare_charts_with_report(html_old, meta_new, previous_snapshot=snap1)

        # 2. 更新座位图到 42 格，但比例句「约四分之一」和讲稿仍停留在旧述 -> 精准提示两者过时；「24 小时自助还书」绝不被改写也不误报
        html_updated_grid = html_old.replace(_seat_grid_html(24), _seat_grid_html(42))
        out2, _, rep2 = prepare_charts_with_report(html_updated_grid, meta_new, previous_snapshot=snap1)
        self.assertIn("东厅 22 时有 42 人", out2)
        self.assertIn("馆外提供 24 小时自助还书服务。", out2)
        self.assertNotIn("42 小时自助还书", out2)
        self.assertEqual(len(rep2["value_diffs"]), 1)
        self.assertEqual((rep2["value_diffs"][0]["old"], rep2["value_diffs"][0]["new"]), (24, 42))
        kinds = {item["kind"] for item in rep2["stale_reviews"]}
        self.assertEqual(kinds, {"review_copy", "speaker_notes"})
        self.assertTrue(any("约四分之一" in item["text"] for item in rep2["stale_reviews"]))

        # 3. 讲稿仅含「24 小时自助还书」不含真实旧读数时，不误报 speaker_notes
        meta_notes_safe = _night_meta(42, notes="馆外维持 24 小时自助还书，晚间开放方案待评审。")
        _, _, rep3 = prepare_charts_with_report(html_updated_grid, meta_notes_safe, previous_snapshot=snap1)
        self.assertEqual({item["kind"] for item in rep3["stale_reviews"]}, {"review_copy"})

    def test_count_diagram_distinguishes_zero_missing_and_closed_states(self) -> None:
        base_wrap = (
            '<section class="slide">'
            '<div data-yf-native-chart="seats" style="left:100px;top:300px;width:1200px;height:480px"></div>'
            "{grid}</section>"
        )
        # 零值 0：0 个亮格合法，且误标 missing/closed 会报错
        _, _, rep_zero = prepare_charts_with_report(base_wrap.format(grid=_seat_grid_html(0)), _night_meta(0))
        self.assertEqual(rep_zero["count_checks"][0]["state"], "zero")
        with self.assertRaisesRegex(ValueError, "状态冲突"):
            prepare_charts_with_report(
                base_wrap.format(grid=_seat_grid_html(0, state_attr="missing")), _night_meta(0)
            )

        # 缺测 null：画成普通 0 格空厅必须拒绝，显式标明 data-yf-state="missing" 才通过
        with self.assertRaisesRegex(ValueError, "缺测"):
            prepare_charts_with_report(base_wrap.format(grid=_seat_grid_html(0)), _night_meta(None))
        _, _, rep_missing = prepare_charts_with_report(
            base_wrap.format(grid=_seat_grid_html(0, state_attr="missing", extra_text="22 时缺测")),
            _night_meta(None),
        )
        self.assertEqual(rep_missing["count_checks"][0]["state"], "missing")

        # 闭馆 closed：画成普通 0 格空厅必须拒绝，显式标明闭馆状态才通过
        meta_closed = _night_meta(0, east_22_state="closed")
        with self.assertRaisesRegex(ValueError, "闭馆"):
            prepare_charts_with_report(base_wrap.format(grid=_seat_grid_html(0)), meta_closed)
        _, _, rep_closed = prepare_charts_with_report(
            base_wrap.format(grid=_seat_grid_html(0, state_attr="closed", extra_text="22 时已闭馆")),
            meta_closed,
        )
        self.assertEqual(rep_closed["count_checks"][0]["state"], "closed")

    def test_native_pptx_audit_reports_snapshot_diffs_and_review_sources(self) -> None:
        prs = Presentation()
        s = _solid_slide(prs)
        meta1 = _night_meta(24)
        snap1 = chart_snapshot(meta1)
        spec2 = _night_meta(42)["slides"][0]["charts"][0]
        build.pptx_chart(s, spec2, 6350, 6350)
        _add_tb(s, "100 个座位，约四分之一还坐着人。", 80, 40)
        bind_review_sources(prs, [{"page": 1, "source": "seats:0:2", "text": "100 个座位，约四分之一还坐着人。"}])
        errors, warnings = [], []
        report = audit_charts(prs, errors, warnings, previous_snapshot=snap1)
        self.assertEqual(errors, [])
        self.assertEqual(len(report["value_diffs"]), 1)
        self.assertEqual(len(report["stale_reviews"]), 1)
        self.assertTrue(any("约四分之一" in w for w in warnings))

    # --- 优先 2：按需区域背景对比度分析（深/浅/局部高亮照片方向建议 + PPTX 结构化定位） ---

    def test_region_background_analysis_on_dark_light_and_highlight_photos(self) -> None:
        # 1. 深照片（顶部较暗、底部亮斑）：暗字放在暗区不清晰 -> 推荐移向下方亮区
        im_dark_top = Image.new("RGB", (600, 360), (18, 22, 28))
        ImageDraw.Draw(im_dark_top).rectangle((0, 270, 600, 360), fill=(242, 240, 236))
        risks1 = verify_deck.analyze_region_background_risks(
            im_dark_top,
            [{"role": "text", "selector": "h1", "text": "夜读人数", "bbox": [40, 30, 320, 90], "fg_rgb": [24, 24, 28], "threshold": 4.5}],
            slide_number=1,
        )
        self.assertEqual(len(risks1), 1)
        self.assertLess(risks1[0]["min_contrast"], 1.5)
        self.assertIn("下方", risks1[0]["suggestion"])

        # 2. 局部高亮照片（左上亮斑穿过白字、左侧/上方其余偏暗或右侧纯净深区）：白字在亮斑上低对比 -> 建议移至右侧
        im_spot = Image.new("RGB", (600, 360), (240, 238, 232))
        ImageDraw.Draw(im_spot).rectangle((420, 0, 600, 360), fill=(18, 24, 34))
        risks2 = verify_deck.analyze_region_background_risks(
            im_spot,
            [{"role": "text", "selector": "p", "text": "高亮穿字", "bbox": [40, 40, 260, 120], "fg_rgb": [250, 250, 250], "threshold": 4.5}],
            slide_number=2,
        )
        self.assertEqual(len(risks2), 1)
        self.assertIn("右侧", risks2[0]["suggestion"])

        # 3. 细线/空座边界采样：低对比线框报 line 风险与去纹建议
        im_stripe = Image.new("RGB", (400, 240), (190, 190, 190))
        risks3 = verify_deck.analyze_region_background_risks(
            im_stripe,
            [{"role": "line", "selector": "i.seat", "text": "", "bbox": [100, 100, 130, 130], "fg_rgb": [160, 160, 160], "threshold": 3.0, "sample_mode": "edge"}],
            slide_number=3,
        )
        self.assertEqual(len(risks3), 1)
        self.assertEqual(risks3[0]["role"], "line")
        self.assertLess(risks3[0]["min_contrast"], 3.0)

        # 4. 无法采样时返回 manual_review 且不编造分数
        risks4 = verify_deck.analyze_region_background_risks(
            im_stripe,
            [{"role": "text", "selector": "p", "text": "未知底色", "bbox": [10, 10, 10, 10], "fg_rgb": None}],
            slide_number=4,
        )
        self.assertEqual(risks4[0]["status"], "manual_review")
        self.assertIsNone(risks4[0]["min_contrast"])

    def test_pptx_background_risks_structured_and_no_fabricated_score(self) -> None:
        prs = Presentation()
        s = _solid_slide(prs)
        with tempfile.TemporaryDirectory() as tmp:
            img_path = Path(tmp) / "photo.png"
            Image.new("RGB", (1920, 1080), (110, 120, 130)).save(img_path)
            s.shapes.add_picture(str(img_path), 0, 0, prs.slide_width, prs.slide_height)
            _add_tb(s, "压在照片上的真实标题说明", 80, 120, 500, 80, pt=24, color="222222", name="title_on_photo")
            pptx_path = Path(tmp) / "deck.pptx"
            prs.save(pptx_path)
            res = verify_first_draft.audit(pptx_path, delivery_mode="static")
        bg_risks = res["quality"]["background_risks"]
        self.assertTrue(bg_risks)
        hit = next(r for r in bg_risks if r["shape"] == "title_on_photo")
        self.assertEqual(hit["status"], "manual_review")
        self.assertIsNone(hit["min_contrast"])
        self.assertEqual(len(hit["bbox_pct"]), 4)
        self.assertIn("图片", hit["reason"])

    # --- 优先 3：对象联动语义/单位核验、有意计数器与静态/模板模式 ---

    def test_morph_unit_mismatch_flagged_while_same_subject_and_counter_pass(self) -> None:
        self.assertEqual(extract_units("约 108 元"), ["元"])
        self.assertEqual(extract_units("东厅 24 人"), ["人"])

        # 场景 A：把「108 元」错接到「108 人」，即使同名也必提醒单位冲突，且不计入无风险主体
        prs_bad = Presentation()
        s1 = _solid_slide(prs_bad)
        s2 = _solid_slide(prs_bad)
        _add_tb(s1, "每小时成本 108 元", 80, 140, 360, 70, pt=28, name="!!hourly")
        _add_tb(s2, "高峰在座 108 人", 420, 260, 360, 70, pt=28, name="!!hourly")
        _apply_slide_transition(s2, "morph", 800, native_morph=True)
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "bad.pptx"
            prs_bad.save(p)
            res_bad = verify_first_draft.audit(p)
        pair = res_bad["quality"]["visible_pair_coverage"]["pairs"][0]
        self.assertEqual(pair["subject_pairs"][0]["kind"], "unit_mismatch")
        self.assertEqual(pair["subject_pairs"][0]["from_units"], ["元"])
        self.assertEqual(pair["subject_pairs"][0]["to_units"], ["人"])
        self.assertEqual(pair["subjects"], [])
        self.assertTrue(any("单位" in w for w in res_bad["warnings"]))

        # 场景 B：同一时刻「24 人」从封面移到明细，以及显式计数器（52 人 -> 24 人）均正常通过
        prs_ok = Presentation()
        a1 = _solid_slide(prs_ok)
        a2 = _solid_slide(prs_ok)
        _add_tb(a1, "24 人", 90, 140, 240, 90, pt=48, name="!!east22")
        _add_tb(a2, "24 人", 520, 260, 240, 90, pt=28, name="!!east22")
        _add_tb(a1, "52 人", 90, 300, 220, 70, pt=28, name="!!clock", descr="yf-counter=1")
        _add_tb(a2, "24 人", 520, 380, 220, 70, pt=28, name="!!clock", descr="yf-counter=1")
        _apply_slide_transition(a2, "morph", 800, native_morph=True)
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "ok.pptx"
            prs_ok.save(p)
            res_ok = verify_first_draft.audit(p)
        pair_ok = res_ok["quality"]["visible_pair_coverage"]["pairs"][0]
        kinds_by_anchor = {row["anchor"]: row["kind"] for row in pair_ok["subject_pairs"]}
        self.assertEqual(kinds_by_anchor["!!east22"], "consistent")
        self.assertEqual(kinds_by_anchor["!!clock"], "counter_change")
        self.assertIn("!!east22", pair_ok["subjects"])
        self.assertIn("!!clock", pair_ok["subjects"])
        self.assertEqual(pair_ok["review"], [])

    def test_static_and_template_delivery_modes_exempt_morph_requirement(self) -> None:
        prs = Presentation()
        s1 = _solid_slide(prs)
        s2 = _solid_slide(prs)
        _add_tb(s1, "静态页面一：东厅 22 时在座 24 人", 80, 120, 620, 80, pt=28)
        _add_tb(s2, "静态页面二：多开一小时估算 108 元", 80, 120, 620, 80, pt=28)
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "static.pptx"
            prs.save(p)
            res_motion = verify_first_draft.audit(p, delivery_mode="motion")
            res_static = verify_first_draft.audit(p, delivery_mode="static")
            res_tpl = verify_first_draft.audit(p, delivery_mode="template")
        self.assertFalse(res_motion["ok"])
        self.assertTrue(res_static["ok"], res_static["errors"])
        self.assertTrue(res_tpl["ok"], res_tpl["errors"])
        self.assertEqual(res_static["delivery_mode"], "static")


if __name__ == "__main__":
    unittest.main()
