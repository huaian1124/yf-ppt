"""核对可编辑图表的缓存、工作簿和已绑定的正文，不刷新外部链接。"""
from __future__ import annotations

from hashlib import sha256
from io import BytesIO
import json
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

from lxml import etree
from pptx.oxml.xmlchemy import OxmlElement

from chart_delivery import (_match_review_diffs, change_summary, diff_chart_snapshots,
                            reading_grid, resolve_value, series_grid)

_EXT = "{D71840A9-08A9-4DF2-B2EE-24793B9B92FD}"
_TAG = "{urn:yf-ppt:chart:1}source"


def mark(shape, **values):
    """用标准扩展节点记录来源，不占用读屏软件读取的替代文字。"""
    prop = shape._element.xpath("./*/p:cNvPr")[0]
    nodes = prop.xpath("./a:extLst")
    extensions = nodes[0] if nodes else OxmlElement("a:extLst")
    if not nodes:
        prop.append(extensions)
    ext = OxmlElement("a:ext")
    ext.set("uri", _EXT)
    etree.SubElement(ext, _TAG, attrib=values)
    extensions.append(ext)


def _source(shape):
    nodes = shape._element.xpath("./*/p:cNvPr/a:extLst/a:ext")
    return next((n.find(_TAG).attrib for n in nodes if n.get("uri") == _EXT and n.find(_TAG) is not None), {})


def _hash(grid):
    # 按 Excel 的十进制精度归一，保留空值、文本和顺序。
    rows = [[format(x, ".15g") if type(x) in (int, float) else x for x in row] for row in grid]
    return sha256(json.dumps(rows, ensure_ascii=False).encode()).hexdigest()


def register_chart(frame, spec):
    states = [r.get("states") for r in spec["series"]]
    extra = {"states": json.dumps(states)} if any(states) else {}
    mark(frame, chart=spec["id"], digest=_hash(series_grid(spec)),
         fmt=str(spec.get("number_format", "")), unit=str(spec.get("unit") or ""), **extra)
    prop = frame._element.xpath("./*/p:cNvPr")[0]
    if not prop.get("descr"):
        names = "、".join(str(s["name"]) for s in spec["series"])
        cats = spec["categories"]
        scope = str(cats[0]) if len(cats) == 1 else f"{cats[0]}至{cats[-1]}"
        prop.set("descr", str(spec.get("alt") or f"{spec.get('title') or names}。{scope}，{len(cats)} 项。"
                              + (f"单位为{spec['unit']}。" if spec.get("unit") else "")))


def _text_shape(pptx, page, value, anchor, expr):
    text = "".join(value.split())
    shapes = [sh for sh in pptx.slides[page - 1].shapes if sh.has_text_frame
              and (not anchor or sh.name == "!!" + anchor) and "".join(sh.text.split()) == text]
    if len(shapes) != 1:
        raise ValueError(f"P{page} {expr} 需匹配唯一的正文文本框。同文时请指定 data-morph-id。")
    return shapes[0]


def bind_values(pptx, bindings):
    for page, expr, template, value, anchor in bindings:
        mark(_text_shape(pptx, page, value, anchor, expr), ref=expr, template=template)


def bind_review_sources(pptx, review_refs):
    for item in review_refs or ():
        text, expr = str(item.get("text") or ""), str(item["source"])
        shape = _text_shape(pptx, int(item["page"]), text, item.get("anchor"), expr)
        mark(shape, review_source=expr, review_text=text)


def _workbook(blob):
    # shortcut: 仅接受静态单表和普通的纵向 A1 引用。多表、公式或外链留给原软件核实。
    with ZipFile(BytesIO(blob)) as z:
        if len(z.infolist()) > 2048 or sum(e.file_size for e in z.infolist()) > 32 * 1024**2:
            raise NotImplementedError("工作簿超过静态检查预算")
        sheets = ET.fromstring(z.read("xl/workbook.xml")).findall(".//{*}sheet")
        if len(sheets) != 1 or any("externalLinks/" in n for n in z.namelist()):
            raise NotImplementedError("多表或外部引用")
        rid = sheets[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next((r.get("Target") for r in rels if r.get("Id") == rid and r.get("TargetMode") != "External"), "")
        if not re.fullmatch(r"(?:/xl/)?worksheets/sheet\d+\.xml", target):
            raise NotImplementedError("非常规工作表路径")
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            shared = ["".join(x.text or "" for x in si.iterfind(".//{*}t"))
                      for si in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        cells = {}
        for node in ET.fromstring(z.read(target.lstrip("/") if target.startswith("/") else "xl/"+target)).iterfind(".//{*}c"):
            ref, kind = node.get("r"), node.get("t", "n")
            if node.find("{*}f") is not None or kind not in ("s", "n", "inlineStr", "str"):
                raise NotImplementedError(f"{ref} 含公式或特殊单元格")
            raw = node.findtext("{*}v")
            if kind == "s":
                raw = shared[int(raw)]
            elif kind == "inlineStr":
                raw = "".join(t.text or "" for t in node.iterfind(".//{*}t"))
            elif kind == "n" and raw is not None:
                raw = float(raw)
            cells[ref] = raw
        return sheets[0].get("name"), cells


def _compare(series, sheet, cells, label, errors):
    count = 0
    for key in ("tx", "cat", "val"):
        refs = series._element.xpath(f"./c:{key}/c:strRef | ./c:{key}/c:numRef")
        if len(refs) != 1:
            raise NotImplementedError("缺少普通单列引用")
        ref = refs[0]
        addr = ref.findtext("{*}f") or ""
        match = re.fullmatch(r"(.+)!\$?([A-Z]{1,3})\$?(\d+)(?::\$?\2\$?(\d+))?", addr)
        if not match or match[1].strip("'").replace("''", "'") != sheet:
            raise NotImplementedError("复杂引用或跨表引用")
        start = int(match[3])
        length = int(match[4] or match[3]) - start + 1
        cache = ref.find("{*}numCache")
        numeric = cache is not None
        if cache is None:
            cache = ref.find("{*}strCache")
        if cache is None or not 0 < length <= 100000:
            raise NotImplementedError("缺少缓存或范围异常")
        if int(cache.find("{*}ptCount").get("val")) != length:
            errors.append(f"{label} {addr} 引用范围与缓存长度不一致。")
            continue
        points = {}
        for pt in cache.findall("{*}pt"):
            index = int(pt.get("idx"))
            if index in points or not 0 <= index < length:
                raise ValueError("图表数据点编号重复或越界")
            item = pt.findtext("{*}v")
            points[index] = float(item) if numeric and item is not None else item
        for idx in range(length):
            cell = match[2] + str(start + idx)
            v, actual = points.get(idx), cells.get(cell)
            if isinstance(v, float) and isinstance(actual, float):
                same = format(v, ".15g") == format(actual, ".15g")
            else:
                same = v == actual
            if not same and len(errors) < 40:
                errors.append(f"{label} {cell} 图表缓存 {v} 与工作簿 {actual} 不一致。")
            if key == "val" and v is not None:
                count += 1
    return count


def split_labels(chart, spec, height_pt, width_pt):
    """逐点写出非缺测值。共同贴边时向图内排，并横向分流两个原生标签。"""
    from copy import deepcopy
    from pptx.enum.chart import XL_DATA_LABEL_POSITION as Position

    plot = chart.plots[0]
    rows = [row["values"] for row in spec["series"]]
    if len(rows) != 2 or spec.get("type", "").lower() != "line":
        raise ValueError("split 仅用于两条折线。")
    lo, hi = spec.get("minimum_scale"), spec.get("maximum_scale")
    values = [v for row in rows for v in row if v is not None]
    if not values:
        return
    lo = min(0, min(values)) if lo is None else lo
    hi = max(0, max(values)) if hi is None else hi
    size = float(spec.get("font_size", 17))
    # shortcut: 自动轴界及绘图区按数据和图框估算，密集长标签仍需核对渲染。
    padding = max(0, hi-lo) * size * 2.85 / max(height_pt, 1)
    for j, series in enumerate(plot.series):
        labels = series.data_labels
        # python-pptx 新建系列时已含 showVal=0，须继承整套图级样式并保留逐点强调。
        points = labels._element.xpath("./c:dLbl")
        labels._element[:] = points + [deepcopy(el) for el in plot.data_labels._element]
        for i, value in enumerate(rows[j]):
            if value is None:
                continue
            other = rows[1-j][i]
            up = other is None or value > other or (value == other and j == 0)
            near_floor = min(value, other if other is not None else value) <= lo + padding
            near_top = max(value, other if other is not None else value) >= hi - padding
            inward = near_floor != near_top
            if inward:
                up = near_floor
            label = series.points[i].data_label
            label.position = Position.ABOVE if up else Position.BELOW
            point = labels._element.get_dLbl_for_point(i)
            if point is not None:
                for node in point.xpath("./c:showVal"):
                    node.set("val", "1")
                if inward and other is not None and abs(value - other) <= 2 * padding:
                    from motion_kit.palette import wcag_contrast
                    backgrounds = labels._element.xpath("./c:spPr/a:solidFill/a:srgbClr")
                    color = series.format.line.color.rgb
                    if backgrounds and wcag_contrast(str(color), backgrounds[0].get("val")) >= 4.5:
                        if not point.xpath(".//a:defRPr/a:solidFill"):
                            label.font.color.rgb = color
                    layout = OxmlElement("c:layout")
                    manual = OxmlElement("c:manualLayout")
                    layout.append(manual)
                    shift = min(0.32 / len(rows[j]), size * 1.25 / width_pt)
                    for key, offset in (("x", shift if j else -shift),
                                        ("y", (-1 if up else 1) * size * .65 / height_pt)):
                        node = OxmlElement("c:" + key)
                        node.set("val", str(round(offset, 6)))
                        manual.append(node)
                    point.insert(1, layout)


def _table_values(table):
    return [[cell.text for cell in row.cells] for row in table.rows]


def _set_cell_border(tc_pr, tag_name: str, pt_width: float, hex_color: str | None) -> None:
    """设置原生表格单元格单边边框；hex_color 为 None 或 pt_width <= 0 时显式写入 noFill 清除竖线。"""
    from pptx.oxml.ns import qn

    old = tc_pr.find(qn(tag_name))
    if old is not None:
        tc_pr.remove(old)
    ln = OxmlElement(tag_name)
    if not hex_color or pt_width <= 0:
        ln.append(OxmlElement("a:noFill"))
    else:
        ln.set("w", str(max(1, round(pt_width * 12700))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        sfill = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", hex_color.lstrip("#").upper())
        sfill.append(srgb)
        ln.append(sfill)
    # DrawingML 要求 a:lnL/a:lnR/a:lnT/a:lnB 位于 a:solidFill / a:noFill 之前
    fill_anchor = next((ch for ch in tc_pr if ch.tag in (qn("a:solidFill"), qn("a:noFill"), qn("a:gradFill"))), None)
    if fill_anchor is not None:
        tc_pr.insert(list(tc_pr).index(fill_anchor), ln)
    else:
        tc_pr.append(ln)


def add_reading_table(
    slide,
    frame,
    spec,
    ink,
    bg,
    *,
    accent_hex: str | None = None,
    header_bg: str | None = None,
    hairline_hex: str | None = None,
):
    """出版级 Booktabs 三线读数表：零竖线、表头微染底、首列左对齐、数值列右对齐且锁定 <a:ea> 中文字体。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    from pptx.util import Pt

    grid = reading_grid(spec)
    rows, cols = len(grid), len(grid[0])
    height = Pt(rows * 30)
    if frame.height < height + Pt(135) or frame.width < Pt(cols * 42):
        raise ValueError(f"图表 {spec['id']} 放不下原生读数表，请增大图框或拆页。")
    frame.height -= height + Pt(12)
    box = slide.shapes.add_table(rows, cols, frame.left, frame.top + frame.height + Pt(12),
                                 frame.width, height)
    box.name = f"{spec['id']} 读数表"
    table = box.table

    # 清除 Office 默认蓝色表格样式与杂乱竖格线，交由出版级三线规则精确控制
    tbl_pr = table._tbl.find(qn("a:tblPr"))
    if tbl_pr is not None:
        for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
            tbl_pr.set(attr, "0")
        for sid in tbl_pr.findall(qn("a:tableStyleId")):
            tbl_pr.remove(sid)

    ink_hex = str(ink).lstrip("#").upper()
    bg_hex = str(bg).lstrip("#").upper()
    hdr_hex = str(header_bg or bg_hex).lstrip("#").upper()
    top_rule_hex = str(accent_hex or ink_hex).lstrip("#").upper()
    hair_hex = str(hairline_hex or "D8D4CC").lstrip("#").upper()
    font_name = frame.chart.font.name

    for i, row in enumerate(grid):
        is_header = (i == 0)
        is_last = (i == rows - 1)
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.text = str(value)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.margin_left = cell.margin_right = Pt(8)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

            tc_pr = cell._tc.get_or_add_tcPr()
            # 零竖线 + 顶 1.5pt 主色/墨线 + 表头下 1.0pt 墨线 + 行间 0.5pt 发丝线 + 末行 1.25pt 收底线
            _set_cell_border(tc_pr, "a:lnL", 0.0, None)
            _set_cell_border(tc_pr, "a:lnR", 0.0, None)
            _set_cell_border(tc_pr, "a:lnT", 1.5 if is_header else 0.0, top_rule_hex if is_header else None)
            if is_header:
                _set_cell_border(tc_pr, "a:lnB", 1.0, ink_hex)
            elif is_last:
                _set_cell_border(tc_pr, "a:lnB", 1.25, ink_hex)
            else:
                _set_cell_border(tc_pr, "a:lnB", 0.5, hair_hex)

            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(hdr_hex if is_header else bg_hex)
            p = cell.text_frame.paragraphs[0]
            # 首列（系列名）左对齐，数据列右对齐，便于纵向扫读比较数量级
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
            for run in p.runs:
                run.font.name = font_name
                run.font.size = Pt(14)
                run.font.bold = is_header or (j == 0)
                run.font.color.rgb = ink
                rpr = run._r.get_or_add_rPr()
                ea = rpr.find(qn("a:ea"))
                if ea is None:
                    ea = OxmlElement("a:ea")
                    rpr.append(ea)
                ea.set("typeface", font_name)
    mark(box, table=spec["id"], digest=_hash(_table_values(table)))


def audit_charts(deck, errors, warnings, *, previous_snapshot: dict | None = None):
    report = {
        "charts": 0,
        "values_checked": 0,
        "bindings_checked": 0,
        "unverified": [],
        "value_diffs": [],
        "stale_reviews": [],
    }
    charts, bindings, review_shapes = {}, [], []
    curr_snap_charts = {}
    for page, slide in enumerate(deck.slides, 1):
        if slide._element.get("show") in ("0", "false"):
            continue
        for shape in slide.shapes:
            if not shape.has_chart:
                if shape.has_table:
                    info = _source(shape)
                    if info.get("table") and info.get("digest") != _hash(_table_values(shape.table)):
                        errors.append(f"P{page} {shape.name} 与生成时读数不一致，请核对图表和原始数据。")
                if shape.has_text_frame:
                    info = _source(shape)
                    if info.get("ref"):
                        bindings.append((page, shape.text, info))
                    if info.get("review_source"):
                        review_shapes.append((page, shape.text, info))
                continue
            src = _source(shape)
            label = f"P{page} 图表 {shape.name}"
            report["charts"] += 1
            try:
                chart = shape.chart
                if src.get("chart"):
                    key = src["chart"]
                    if key in charts:
                        errors.append(f"{label} 来源 ID 重复。")
                    spec = dict(id=key, number_format=src.get("fmt"),
                                categories=[str(c.label) for c in chart.plots[0].categories],
                                series=[dict(name=s.name, values=list(s.values)) for s in chart.series])
                    for row, states in zip(spec["series"], json.loads(src.get("states", "[]"))):
                        row["states"] = states
                    if "unit" in src:
                        spec["unit"] = src["unit"]
                    charts[key] = spec
                    curr_snap_charts[key] = dict(spec, page=page)
                    if _hash(series_grid(spec)) != src.get("digest"):
                        errors.append(f"{label} 数值、系列或类别与生成时不一致，请复核来源与正文后重新生成。")
                part = chart.part.chart_workbook.xlsx_part
                if part is None:
                    raise NotImplementedError("无内嵌工作簿")
                sheet, cells = _workbook(part.blob)
                for series in chart.series:
                    report["values_checked"] += _compare(series, sheet, cells, label, errors)
            except NotImplementedError as exc:
                report["unverified"].append(f"{label} {exc}，需用目标软件复核。")
            except (BadZipFile, KeyError, IndexError, AttributeError, ValueError, TypeError, ET.ParseError) as exc:
                (errors if src.get("chart") else report["unverified"]).append(f"{label} 工作簿或缓存无法完整读取：{exc}")
    for page, text, info in bindings:
        try:
            new = info["template"].replace("{value}", resolve_value(info["ref"], charts))
            if "".join(new.split()) != "".join(text.split()):
                errors.append(f"P{page} {info['ref']} 标注与图表不一致，应为「{new}」。")
            report["bindings_checked"] += 1
        except (ValueError, KeyError) as exc:
            errors.append(f"P{page} 无法核对正文引用：{exc}")

    diffs = diff_chart_snapshots(previous_snapshot, {"charts": curr_snap_charts})
    report["value_diffs"] = diffs
    for page, text, info in review_shapes:
        try:
            matched = _match_review_diffs(info["review_source"], diffs, charts)
        except ValueError as exc:
            errors.append(f"P{page} 无法核对说明引用：{exc}")
            continue
        plain = " ".join(text.split())
        if matched and plain == " ".join(str(info.get("review_text") or "").split()):
            delta_txt = change_summary(matched)
            msg = f"P{page} 说明「{plain[:40]}」关联的数据已变更（{delta_txt}），请复核是否过时。"
            report["stale_reviews"].append(dict(
                page=page, kind="review_copy", source=info["review_source"],
                text=plain, changes=matched, message=msg))
            warnings.append(msg)
    warnings.extend(report["unverified"])
    return report
