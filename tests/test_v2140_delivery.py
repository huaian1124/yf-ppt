"""用独立合成输入核对网页、原生文件与跨页报告。"""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile, ZIP_DEFLATED
import sys

from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from build import pptx_chart
from chart_delivery import prepare_charts, resolve_value
from native_charts import audit_charts, bind_values
from verify_first_draft import audit
from text_review import analyze_morph_pair_semantics, set_title
from html_to_pptx import _apply_slide_transition


def spec(key="a"):
    return dict(id=key, type="line", box=[54, 180, 1600, 660], categories=["八点", "九点", "十点"],
                series=[dict(name="东厅", values=[84, 52, 24])])


def slot(key="a", body=""):
    return f'<section class="slide"><div data-yf-native-chart="{key}">{body}</div></section>'


def pages(*specs):
    return {"slides": [{"charts": [s]} for s in specs]}


def replace_part(data, path, change):
    buf = BytesIO()
    with ZipFile(BytesIO(data)) as z, ZipFile(buf, "w", ZIP_DEFLATED) as out:
        assert path in z.namelist()
        for name in z.namelist():
            blob = z.read(name)
            out.writestr(name, change(blob) if name == path else blob)
    return buf.getvalue()


def page(d):
    d.slide_width, d.slide_height = Pt(960), Pt(540)
    s = d.slides.add_slide(d.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
    return s


def text(s, value, x=100, y=120, size=24, color="101010", name=None, width=430):
    f = s.shapes.add_textbox(Pt(x), Pt(y), Pt(width), Pt(60))
    for part in value.split("|"):
        run = f.text_frame.paragraphs[0].add_run()
        run.text = part
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor.from_string(color)
    if name:
        f.name = name
    return f


def review(d):
    with TemporaryDirectory() as tmp:
        p = Path(tmp)/"test.pptx"
        d.save(p)
        return audit(p, strict_aesthetic=True)


class WebTests(TestCase):
    def test_range_and_reading_copy(self):
        s = spec()
        s["series"].append(dict(name="西厅", values=[0, None, -1.5]))
        s["unit"] = "人"
        html, refs = prepare_charts(slot().replace("</section>", '<p data-yf-value="a:0:1-2">少了 {value} 人</p></section>'), pages(s))
        self.assertIn("少了 28 人", html)
        self.assertIn("缺测", html)
        self.assertIn('scope="row"', html)
        self.assertIn(">0</td>", html)
        self.assertIn("系列（人）", html)
        self.assertEqual(refs[0][3], "少了 28 人")
        with self.assertRaises(ValueError):
            resolve_value("a:1:0-1", {"a": s})

    def test_foreign_and_misplaced_markers(self):
        for src in (slot("b")+slot(), slot()+slot(), slot(), "<!--"+slot()+"-->"+slot("b")):
            with self.subTest(src=src), self.assertRaises(ValueError):
                prepare_charts(src, pages(spec(), spec("b")))

    def test_escaped_and_percent(self):
        s = spec()
        s["categories"][0] = "<img onerror=x>"
        s["number_format"] = "0.0%"
        s["series"][0]["values"][0] = .125
        html, _ = prepare_charts(slot(), pages(s))
        self.assertIn("12.5%", html)
        self.assertIn("&lt;img", html)
        self.assertNotIn("<img ", html)

    def test_no_changes_to_author_svg_or_scripts(self):
        raw = '<script>let k = "data-yf-native-chart";</script>\n' + slot(body='<svg><rect width="40" height="24"/></svg>')
        self.assertEqual(prepare_charts(raw, pages(spec()))[0], raw)

    def test_geometry_and_intentional_relayout(self):
        raw = slot().replace("<div ", '<div style="left:360px" ')
        s = spec()
        with self.assertRaisesRegex(ValueError, "left"):
            prepare_charts(raw, pages(s))
        s["web_layout"] = "independent"
        self.assertIn("<table", prepare_charts(raw, pages(s))[0])

    def test_changed_table_and_plain_values(self):
        html, _ = prepare_charts(slot(), pages(spec()))
        self.assertEqual(prepare_charts(html, pages(spec()))[0], html)
        for raw in (html.replace(">24<", ">42<"), slot(body="东厅 84、52、42")):
            with self.assertRaisesRegex(ValueError, "不一致"):
                prepare_charts(raw, pages(spec()))

    def test_no_implicit_references(self):
        for body in ('<div data-yf-value="a:0:3"></div>', '<div data-yf-value="a:0:2">42</div>'):
            with self.assertRaises(ValueError):
                prepare_charts(slot().replace("</section>", body+"</section>"), pages(spec()))

    def test_reject_bad_values(self):
        for x in (True, "20", float("nan"), float("inf")):
            s = spec()
            s["series"][0]["values"][1] = x
            with self.assertRaises(ValueError):
                prepare_charts(slot(), pages(s))


class NativeTests(TestCase):
    def make(self, data=None):
        d = Presentation()
        slide = page(d)
        pptx_chart(slide, data or spec(), 6350, 6350)
        return d

    def test_chart_types_and_empty_cells(self):
        for kind in ("column", "bar", "stacked_column", "stacked_bar", "line", "area", "pie", "doughnut"):
            data = spec()
            data["type"] = kind
            data["series"][0]["values"] = [0, None, 0.23]
            r = review(self.make(data))
            self.assertTrue(r["ok"], (kind, r["errors"]))
            self.assertEqual(r["quality"]["chart_integrity"]["values_checked"], 2)
            self.assertFalse(r["quality"]["chart_integrity"]["unverified"])

    def test_workbook_cache_and_both_changed(self):
        buf = BytesIO()
        self.make().save(buf)
        with ZipFile(buf) as z:
            book = next(f for f in z.namelist() if f.endswith(".xlsx"))
        edit = lambda b: b.replace(b">24<", b">42<")
        for change_book, change_chart in ((False, False), (True, False), (False, True), (True, True)):
            raw = buf.getvalue()
            if change_book:
                raw = replace_part(raw, book, lambda blob: replace_part(blob, "xl/worksheets/sheet1.xml", edit))
            if change_chart:
                raw = replace_part(raw, "ppt/charts/chart1.xml", edit)
            errors = []
            audit_charts(Presentation(BytesIO(raw)), errors, [])
            self.assertEqual(bool(errors), change_book or change_chart, errors)

    def test_check_linked_difference(self):
        d = self.make()
        f = text(d.slides[0], "净减 28 人", y=10)
        bind_values(d, [(1, "a:0:1-2", "净减 {value} 人", "净减 28 人", None)])
        self.assertTrue(review(d)["ok"])
        f.text = "净减 60 人"
        self.assertIn("标注与图表不一致", str(review(d)["errors"]))

    def test_dense_table_is_native_and_checked(self):
        d = self.make(dict(spec(), label_layout="table"))
        shapes = d.slides[0].shapes
        self.assertFalse(shapes[0].chart.plots[0].has_data_labels)
        self.assertTrue(shapes[1].has_table)
        self.assertTrue(review(d)["ok"])
        shapes[1].table.cell(1, 3).text = "42"
        self.assertIn("读数不一致", str(review(d)["errors"]))

    def test_upper_edge_and_crossing(self):
        data = spec()
        data.update(label_layout="split", minimum_scale=0, maximum_scale=100)
        data["series"][0]["values"] = [99, 51, 49]
        data["series"].append(dict(name="西厅", values=[98, 50, 50]))
        chart = self.make(data).slides[0].shapes[0].chart
        for j, ser in enumerate(chart.series):
            points = ser._element.xpath('./c:dLbls/c:dLbl[c:showVal/@val="1"]')
            self.assertEqual(len(points), 3)
            self.assertEqual(points[0].find("{*}dLblPos").get("val"), "b")
            self.assertEqual(float(points[0].find(".//{*}x").get("val")) > 0, bool(j))

    def test_near_zero_ties_and_missing(self):
        data = spec()
        data.update(minimum_scale=0, maximum_scale=15)
        data["series"][0]["values"] = [0, 1, None]
        data["series"].append(dict(name="西厅", values=[1, 1, 8]))
        chart = self.make(data).slides[0].shapes[0].chart
        for j, ser in enumerate(chart.series):
            points = ser._element.xpath('./c:dLbls/c:dLbl[c:showVal/@val="1"]')
            self.assertEqual(len(points), 2+j)
            self.assertTrue(all(p.find("{*}dLblPos").get("val") == "t" for p in points[:2]))
            self.assertEqual(len(ser._element.xpath(".//c:manualLayout")), 2)

    def test_unambiguous_title(self):
        d = Presentation()
        s = page(d)
        title = text(s, "晚课后的一小时")
        text(s, "108", y=220, size=88)
        set_title(s, title.text)
        item = review(d)["pages"][0]
        self.assertTrue(item["title_placeholder"])
        self.assertEqual(item["heading"], title.text)

    def test_short_status_and_metadata(self):
        for value, y, ok in [("暂停", 110, False), ("8%", 120, False), ("仅含一晚", 14, False), ("3 / 8", 471, True)]:
            d = Presentation()
            text(page(d), value, y=y, size=8)
            self.assertEqual(review(d)["ok"], ok)

    def test_same_words_split_and_solid_overlay(self):
        for bg, front, ok in (("101010", False, True), ("FFFFFF", False, False), ("101010", True, False)):
            d = Presentation()
            s = page(d)
            def cover():
                f = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(50), Pt(95), Pt(540), Pt(100))
                f.fill.solid()
                f.fill.fore_color.rgb = RGBColor.from_string(bg)
            if not front:
                cover()
            text(s, "本周|暂停|开放", color="FFFFFF")
            if front:
                cover()
            self.assertEqual(review(d)["ok"], ok)

    def test_units_on_shared_year_and_counter_name(self):
        slide = page(Presentation())
        a, b = (text(slide, label, name="!!encounter") for label in ("2025年 108元预算", "2025年 108人参与"))
        pair = analyze_morph_pair_semantics(a.name, a, b)
        self.assertEqual(pair["kind"], "unit_mismatch")
        self.assertFalse(pair["intentional_counter"])

    def test_all_visible_pairs_and_no_unknown_motion(self):
        for transition in ("push", "prism", "none", "morph"):
            d = Presentation()
            for i in range(4):
                s = page(d)
                if i == 1:
                    s._element.set("show", "0")
                    continue
                text(s, "晚间时段", x=60+i*35, name="!!title")
                if i > 0 and (i == 2 or transition != "none"):
                    _apply_slide_transition(s, "morph" if i == 2 else transition, 720)
            r = review(d)
            q = r["quality"]["visible_pair_coverage"]
            self.assertEqual(q["total"], 2)
            self.assertEqual(q["ratio"], 1 if transition == "morph" else .5)
            self.assertEqual(r["ok"], transition == "morph")
            if transition != "morph":
                self.assertFalse(r["pages"][-1]["moved_anchors"])

    def test_single_page_is_not_zero_coverage(self):
        d = Presentation()
        text(page(d), "夜间开放计划")
        self.assertIsNone(review(d)["quality"]["visible_pair_coverage"]["ratio"])

    def test_only_resizing_a_text_box_is_not_motion(self):
        d = Presentation()
        for i in range(2):
            s = page(d)
            text(s, "同一行文字", name="!!title", width=500+i*60)
            if i:
                _apply_slide_transition(s, "morph", 720)
        report = review(d)
        self.assertFalse(report["ok"])
        self.assertEqual(report["quality"]["visible_pair_coverage"]["with_subject"], 0)

    def test_too_small_for_reading_table(self):
        with self.assertRaisesRegex(ValueError, "读数表"):
            self.make(dict(spec(), box=[50, 50, 540, 160], label_layout="table"))

    def test_confirmed_occlusion_and_uncertain_cut(self):
        for x in (910, 970):
            d = Presentation()
            text(page(d), "表格见附件", x=x)
            r = review(d)
            self.assertEqual(r["ok"], x==910)
            if x==910:
                self.assertTrue(r["pages"][0]["review"])

    def test_numeric_slogan_and_academic_term(self):
        for title, flag in [("2026 赋能校园共创新未来？", True), ("合作共创与创新驱动因素回归分析", False)]:
            d = Presentation()
            s = page(d)
            text(s, title)
            text(s, "108 元", y=230, size=60)
            self.assertEqual("abstract-no-evidence" in review(d)["rule_tiers"]["advisory"], flag)
