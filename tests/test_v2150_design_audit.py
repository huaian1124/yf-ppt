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
from pptx.oxml.xmlchemy import OxmlElement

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

        # 重跑仍有提醒，措辞修订或读数回退才解除，快照变化只报告本次。
        _, _, retry = prepare_charts_with_report(html_updated_grid, meta_new, previous_snapshot=rep2["snapshot"])
        self.assertEqual(retry["value_diffs"], [])
        self.assertEqual(retry["stale_reviews"], rep2["stale_reviews"])
        inserted = html_updated_grid.replace('<section class="slide">', '<section class="slide">'
                                             '<p data-yf-review-source="seats:0:1">21 时清点。</p>')
        _, _, moved = prepare_charts_with_report(inserted, meta_new, previous_snapshot=retry["snapshot"])
        self.assertEqual(moved["stale_reviews"], retry["stale_reviews"])
        for html, meta in [(html_old, meta_old), (html_updated_grid.replace("四分之一", "四成"), meta_notes_safe)]:
            _, _, fixed = prepare_charts_with_report(html, meta, previous_snapshot=retry["snapshot"])
            self.assertEqual(fixed["stale_reviews"], [])

        _, _, again = prepare_charts_with_report(html_updated_grid.replace(_seat_grid_html(42), _seat_grid_html(53)),
                                                 _night_meta(53), previous_snapshot=retry["snapshot"])
        self.assertEqual([(item["changes"][0]["old"], item["changes"][0]["new"])
                          for item in again["stale_reviews"]], [(24, 53)] * 2)

    def test_notes_match_visible_values_including_unit_format_and_rounding(self):
        def inspect(value, unit, fmt, words, prior=None):
            meta = _night_meta(value, notes=words)
            slide = meta["slides"][0]
            slide["review_sources"] = ["seats:0:2"]
            slide["charts"][0].update(unit=unit, number_format=fmt)
            return prepare_charts_with_report('<div data-yf-native-chart="seats"></div>', meta, previous_snapshot=prior)[2]

        for old, new, words, alert in [
            ((.24, "%", "0.0%"), (.42, "%", "0.0%"), "到课率 24.0％", True),
            ((.2401, "%", "0.0%"), (.2402, "%", "0.0%"), "到课率 24.0%", False),
            ((1200, "人", ""), (1400, "人", ""), "到场 1,200 人", True),
            ((24, "人", ""), (42, "人", ""), "票价 24 元，净变化 -24 人", False),
            ((24, "人", ""), (42, "人", ""), "于2026年12月24日提供 24 小时自助服务", False),
            ((24, "人", ""), (42, "人", ""), "2026-12-24 和 2026/12/24，24 号 21:24 开始", False),
            ((24, "人", ""), (42, "人", ""), "开放 00:00—24:00，另行记录到场人数", False),
            ((24, "人", ""), (42, "人", ""), "21:24 到场 24 人", True),
            ((24, "人", ""), (24, "元", ""), "24.0 人到场", True),
            ((.24, "", "0%"), (.24, "", "0"), "到课率 24%", True),
        ]:
            with self.subTest(words=words):
                first = inspect(*old, words)
                changed = inspect(*new, words, first["snapshot"])
                self.assertTrue(changed["value_diffs"])
                self.assertEqual(bool(changed["stale_reviews"]), alert)
                repeat = inspect(*new, words, changed["snapshot"])
                self.assertEqual(changed["stale_reviews"], repeat["stale_reviews"])
                self.assertFalse(inspect(*old, words, repeat["snapshot"])["stale_reviews"])

        notes = "开放 00:00—24:00，实际到场 42 人"
        a = inspect(24, "人", "", notes)
        b = inspect(42, "人", "", notes, a["snapshot"])
        self.assertFalse(b["stale_reviews"])
        self.assertTrue(inspect(24, "人", "", notes, b["snapshot"])["stale_reviews"])

    def test_legacy_percent_snapshot_clears_on_return(self):
        html = '<div data-yf-native-chart="seats"></div><p data-yf-review-source="seats:0:2">约四分之一</p>'
        def update(n, prev=None):
            meta = _night_meta(n, notes="到课率 24.0%")
            meta["slides"][0]["charts"][0].update(unit="%", number_format="0.0%")
            return prepare_charts_with_report(html, meta, previous_snapshot=prev)[2]

        prior = update(.42, update(.24)["snapshot"])["snapshot"]
        del prior["charts"]["seats"]["number_format"]
        for changes in prior["pending_reviews"].values():
            for item in changes.values():
                item.pop("old_label", None)
                item.pop("new_label", None)
        self.assertFalse(update(.24, prior)["stale_reviews"])

    def test_notes_sources_checked_before_first_change(self):
        meta = _night_meta(24)
        meta["slides"][0]["review_sources"] = ["seats:0:99"]
        with self.assertRaisesRegex(ValueError, "引用越界"):
            prepare_charts_with_report('<div data-yf-native-chart="seats"></div>', meta)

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

    def test_closed_point_is_not_a_measurement(self):
        source = '<section class="slide"><div data-yf-native-chart="seats"></div>{}</section>'
        meta = _night_meta(0, east_22_state="closed")
        html, _, report = prepare_charts_with_report(source.format(''), meta)
        self.assertIn(">闭馆</td>", html)
        self.assertNotIn(">0</td>", html)
        with self.assertRaisesRegex(ValueError, "闭馆"):
            prepare_charts_with_report(source.format('<p data-yf-value="seats:0:1-2"></p>'), meta)
        prs = Presentation()
        spec = meta["slides"][0]["charts"][0]
        build.pptx_chart(_solid_slide(prs), dict(spec, label_layout="table"), 6350, 6350)
        shapes = prs.slides[0].shapes
        self.assertIsNone(shapes[0].chart.series[0].values[-1])
        self.assertEqual(shapes[1].table.cell(1, 3).text, "闭馆")
        errors = []
        r = audit_charts(prs, errors, [], previous_snapshot=report["snapshot"])
        self.assertEqual((errors, r["value_diffs"], r["values_checked"]), ([], [], 2))
        self.assertEqual(spec["series"][0]["values"][-1], 0)

    def test_reject_bad_sources_and_incomplete_grid(self):
        for attrs in ('data-yf-review-source="seats:0:3"', 'data-yf-review-source="seats:9"',
                      'data-yf-review-source="seats" data-yf-value="seats:0:0"'):
            with self.subTest(attrs=attrs), self.assertRaises(ValueError):
                prepare_charts_with_report(f'<div data-yf-native-chart="seats"></div><p {attrs}>{{value}}</p>', _night_meta())
        with self.assertRaisesRegex(ValueError, "行列"):
            prepare_charts_with_report('<div data-yf-native-chart="seats"><table><tr><th>系列</th>'
                                       '<th>20 时</th></tr></table></div>', _night_meta())

    def test_native_unit_change_only(self):
        deck = Presentation()
        page = _solid_slide(deck)
        meta = _night_meta(24)
        prior = chart_snapshot(meta)
        spec = meta["slides"][0]["charts"][0]
        spec["unit"] = "元"
        build.pptx_chart(page, spec, 6350, 6350)
        _add_tb(page, "晚十点的人数", 80, 40)
        bind_review_sources(deck, [{"page": 1, "source": "seats:0:2", "text": "晚十点的人数"}])
        result = audit_charts(deck, [], [], previous_snapshot=prior)
        self.assertEqual(len(result["stale_reviews"]), 1)
        self.assertIn("24人→24元", result["stale_reviews"][0]["message"])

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

        _add_tb(s, "另一句", 80, 150)
        ref = {"page": 1, "source": "seats:0:9", "text": "另一句"}
        bind_review_sources(prs, [ref])
        audit_charts(prs, errors, warnings)
        self.assertIn("引用越界", errors[0])
        _add_tb(s, "另一句", 80, 240)
        with self.assertRaisesRegex(ValueError, "唯一"):
            bind_review_sources(prs, [ref])

    # --- 优先 2：按需区域背景对比度分析（深/浅/局部高亮照片方向建议 + PPTX 结构化定位） ---

    def test_native_text_alpha_and_theme_do_not_get_a_guessed_contrast(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "文字.pptx"
            for color, alpha, low in [("DDDDDD", None, True), ("DDDDDD", "100000", True),
                                      ("000000", "20000", True), ("000000", "20%", True),
                                      ("000000", "100000", False), ("000000", "bad", False),
                                      ("000000", "theme", False)]:
                deck = Presentation()
                box = _add_tb(_solid_slide(deck), "本周照明用电量", 60, 90, color=color)
                rgb = box._element.xpath(".//a:rPr/a:solidFill/a:srgbClr")[0]
                if alpha == "theme":
                    scheme = OxmlElement("a:schemeClr")
                    scheme.set("val", "accent1")
                    rgb.getparent().replace(rgb, scheme)
                elif alpha:
                    node = OxmlElement("a:alpha")
                    node.set("val", alpha)
                    rgb.append(node)
                deck.save(path)
                report = verify_first_draft.audit(path, strict_aesthetic=True, delivery_mode="static")
                self.assertEqual("low-contrast-native-text" in report["quality"]["anti_ai_flags"], low)
                if alpha in ("bad", "theme"):
                    self.assertTrue(any("透明度" in s for s in report["pages"][0]["review"]))

    def test_explicit_gradient_needs_review_except_behind_a_solid_panel(self):
        with tempfile.TemporaryDirectory() as folder:
            deck = Presentation()
            page = _solid_slide(deck)
            page.background.fill.gradient()
            _add_tb(page, "开放时间 22 时", 80, 60)
            panel = _add_tb(page, "底板已经遮住渐变", 80, 240)
            panel.fill.solid()
            panel.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
            path = Path(folder) / "渐变.pptx"
            deck.save(path)
            result = verify_first_draft.audit(path, strict_aesthetic=True, delivery_mode="static")
            risks = result["quality"]["background_risks"]
            self.assertEqual([(r["text"], r["min_contrast"]) for r in risks], [("开放时间 22 时", None)])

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
            strict = verify_first_draft.audit(p, strict_aesthetic=True)
            self.assertTrue(any("单位" in e and "元" in e and "人" in e for e in strict["errors"]))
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
