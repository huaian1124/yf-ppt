from __future__ import annotations

import argparse
import base64
import copy
import hashlib
import json
import mimetypes
import os
import re
import shutil
import stat
import sys
from contextlib import contextmanager
from html import unescape
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import quote, unquote, urlsplit
from uuid import uuid4

SKILL = Path(__file__).resolve().parents[1]
ENGINE = SKILL / "engine" / "scripts"
sys.path.insert(0, str(ENGINE))
sys.path.insert(0, str(SKILL / "scripts"))
from chart_delivery import prepare_charts_with_report, chart_data
from export_images import _sha256_file
ASSET_TAG = re.compile(r"<(?:img|source|audio|video)\b[^>]*>", re.I)
ASSET_ATTR = re.compile(r"(\s(?:src|poster|srcset)\s*=\s*)(?:(['\"])(.*?)\2|([^\s'\"<>]+))", re.I | re.S)
CSS_URL = re.compile(r"\burl\(\s*(?:'([^']*)'|\"([^\"]*)\"|([^)'\"\s]+))\s*\)", re.I)
CANVAS_MARKER = re.compile(r"\bdata-canvas\s*=\s*['\"](\d+x\d+)['\"]", re.I)
LATEST_PPTX_POINTER = ".yf-latest-pptx.json"


def local_file(deck: Path, base: Path, raw: str) -> Path:
    url = urlsplit(unescape(raw))
    target = (base / unquote(url.path)).resolve()
    if url.scheme or url.netloc or not target.is_relative_to(deck) or not target.is_file():
        raise ValueError(f"找不到项目内素材或地址越过项目目录：{raw}")
    return target


def offline_html(deck: Path, entry: Path, source: str) -> str:
    cache = {}

    def embed(raw: str) -> str:
        if not raw or raw.startswith(("data:", "#")):
            return raw
        file = local_file(deck, entry.parent, raw)
        if file not in cache:
            mime = mimetypes.guess_type(file.name)[0] or "application/octet-stream"
            data = base64.b64encode(file.read_bytes()).decode("ascii")
            cache[file] = f"data:{mime};base64,{data}"
        return cache[file]

    if re.search(r"<script\b[^>]*\ssrc\s*=|<link\b[^>]*\bstylesheet\b|@import\s", source, re.I):
        raise ValueError("离线 HTML 需要内联脚本和样式，请先移除外链脚本、样式表和 CSS @import。")
    def inline_candidate(candidate: re.Match) -> str:
        # data URI 中间也有逗号。URL 到空白处结束，尾逗号与描述符留给浏览器。
        url = candidate[1].rstrip(",")
        return embed(url) + candidate[0][len(url):]

    def inline_asset(attr: re.Match) -> str:
        prefix, quote_char, quoted, bare = attr.groups()
        value = quoted if quote_char else bare
        if prefix.lstrip().lower().startswith("srcset"):
            value = re.sub(r"([^,\s]\S*)(?:(?<=,)|[^,]*)", inline_candidate, value)
        else:
            value = embed(value)
        mark = quote_char or '"'
        return f"{prefix}{mark}{value}{mark}"

    source = ASSET_TAG.sub(lambda tag: ASSET_ATTR.sub(inline_asset, tag[0]), source)

    def inline_css(match: re.Match) -> str:
        raw = next(v for v in match.groups() if v is not None)
        embedded = embed(raw)
        return match[0] if raw == embedded else f"url({embedded})"

    return CSS_URL.sub(inline_css, source)


def _attach_chart_ea_font(tx_pr_owner, font_name: str) -> None:
    """为原生图表 txPr 补齐 <a:ea>，防止 PowerPoint/WPS 中文字体退回默认宋体或等线。"""
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement

    tx_pr = tx_pr_owner.find(qn("c:txPr"))
    if tx_pr is None:
        return
    for def_rpr in tx_pr.findall(f".//{qn('a:defRPr')}"):
        ea = def_rpr.find(qn("a:ea"))
        if ea is None:
            ea = OxmlElement("a:ea")
            latin = def_rpr.find(qn("a:latin"))
            if latin is not None:
                def_rpr.insert(list(def_rpr).index(latin) + 1, ea)
            else:
                def_rpr.append(ea)
        ea.set("typeface", font_name)


def pptx_chart(slide, spec: dict, px: float, py: float, *, palette: dict | None = None) -> None:
    from html_to_pptx import _has_local_font_hint
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import (
        XL_CHART_TYPE,
        XL_DATA_LABEL_POSITION,
        XL_LEGEND_POSITION,
        XL_MARKER_STYLE,
        XL_TICK_MARK,
    )
    from pptx.oxml.ns import qn
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Pt

    kinds = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "area": XL_CHART_TYPE.AREA,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
        "pie": XL_CHART_TYPE.PIE,
    }
    spec = chart_data(spec)
    x, y, w, h = spec["box"]
    if min(x, y) < 0 or min(w, h) <= 0:
        raise ValueError(f"图表边界无效：{spec['id']}")
    categories = spec["categories"]
    data = CategoryChartData()
    data.categories = categories
    for series in spec["series"]:
        data.add_series(series["name"], series["values"])
    kind = str(spec.get("type", "column")).strip().lower()
    if kind not in kinds:
        raise ValueError(f"图表 {spec['id']} 类型不支持：{kind}（可用：{', '.join(kinds)}）")
    is_radial = kind in ("pie", "doughnut")
    is_stacked = kind in ("stacked_column", "stacked_bar")
    frame = slide.shapes.add_chart(kinds[kind], round(x * px), round(y * py), round(w * px), round(h * py), data)
    frame.name = spec.get("title", spec["id"])
    from native_charts import register_chart
    register_chart(frame, spec)
    chart = frame.chart
    # 禁用 Office 从单一数据系列自动生成的图表标题。
    chart._chartSpace.chart.get_or_add_autoTitleDeleted().set("val", "1")
    chart.has_legend = bool(spec.get("legend", is_radial or len(spec["series"]) > 1))
    if _has_local_font_hint("Noto Sans SC"):
        default_font = "Noto Sans SC"
    elif sys.platform == "darwin":
        default_font = "PingFang SC"
    elif sys.platform == "win32":
        default_font = "Microsoft YaHei"
    else:
        default_font = "Noto Sans CJK SC"
    chart.font.name = spec.get("font", default_font)
    chart.font.size = Pt(spec.get("font_size", 17))
    pal = palette or {}
    surfaces = pal.get("surfaces") if isinstance(pal.get("surfaces"), dict) else {}
    is_dark_pal = str(pal.get("polarity") or "").strip().lower() == "dark"
    default_ink = pal.get("chart_ink", "#26221E")
    default_grid = pal.get("chart_gridline", "#DDD7CE")
    default_series_color = pal.get("accent", "#B84A27")
    muted_series_color = pal.get("muted_series") or ("#969490" if is_dark_pal else "#8A8782")
    ink = RGBColor.from_string(spec.get("ink", default_ink).lstrip("#"))
    chart.font.color.rgb = ink
    _attach_chart_ea_font(chart._chartSpace, chart.font.name)
    if chart.has_legend:
        try:
            pos_map = {
                "top": XL_LEGEND_POSITION.TOP,
                "bottom": XL_LEGEND_POSITION.BOTTOM,
                "right": XL_LEGEND_POSITION.RIGHT,
                "left": XL_LEGEND_POSITION.LEFT,
            }
            leg_pos = pos_map.get(str(spec.get("legend_position", "top")).strip().lower(), XL_LEGEND_POSITION.TOP)
            chart.legend.position = leg_pos
            chart.legend.include_in_layout = False
            chart.legend.font.name = chart.font.name
            chart.legend.font.size = Pt(max(12, int(spec.get("font_size", 17)) - 2))
            chart.legend.font.color.rgb = ink
            _attach_chart_ea_font(chart.legend._element, chart.font.name)
        except Exception:
            pass
    num_fmt = spec.get("number_format")
    grid_hex = spec.get("gridline_color", default_grid).lstrip("#").upper()
    if not is_radial:
        for axis in (chart.category_axis, chart.value_axis):
            axis.major_tick_mark = XL_TICK_MARK.NONE
            axis.minor_tick_mark = XL_TICK_MARK.NONE
            axis.tick_labels.font.name = chart.font.name
            axis.tick_labels.font.size = chart.font.size
            axis.tick_labels.font.color.rgb = ink
            _attach_chart_ea_font(axis._element, chart.font.name)
        # FT/Tufte 出版级骨架：隐去多余数值轴竖线，分类轴保留 0.75pt 细腻基线，水平网格采用 0.5pt 极淡虚线
        try:
            chart.value_axis.format.line.fill.background()
            chart.category_axis.format.line.color.rgb = RGBColor.from_string(grid_hex)
            chart.category_axis.format.line.width = Pt(0.75)
        except Exception:
            pass
        chart.value_axis.has_major_gridlines = True
        gl_line = chart.value_axis.major_gridlines.format.line
        gl_line.color.rgb = RGBColor.from_string(grid_hex)
        gl_line.width = Pt(0.5)
        gl_ln_el = chart.value_axis.major_gridlines._element.find(f".//{qn('a:ln')}")
        if gl_ln_el is not None:
            srgb = gl_ln_el.find(f"./{qn('a:solidFill')}/{qn('a:srgbClr')}")
            if srgb is not None and srgb.find(qn("a:alpha")) is None:
                al = OxmlElement("a:alpha")
                al.set("val", "55000")
                srgb.append(al)
            if gl_ln_el.find(qn("a:prstDash")) is None:
                dash = OxmlElement("a:prstDash")
                dash.set("val", "sysDot")
                gl_ln_el.append(dash)
        for field in ("minimum_scale", "maximum_scale", "major_unit"):
            if field in spec:
                setattr(chart.value_axis, field, spec[field])
        if num_fmt:
            chart.value_axis.tick_labels.number_format = str(num_fmt)
            chart.value_axis.tick_labels.number_format_is_linked = False
    plot = chart.plots[0]
    paired = kind == "line" and len(plot.series) == 2 and spec.get("data_labels", True)
    bounded_pair = paired and ("minimum_scale" in spec or "maximum_scale" in spec)
    layout = spec.get("label_layout", "split" if bounded_pair else "keep")
    if layout not in ("keep", "split", "table"):
        raise ValueError("label_layout 只支持 keep、split 或 table。")
    if layout == "split" and not spec.get("data_labels", True):
        raise ValueError("逐点排布需要启用数据标签。")
    show_values = bool(spec.get("data_labels", True)) and layout != "table"
    if kind in ("column", "stacked_column", "bar", "stacked_bar"):
        plot.gap_width = spec.get("gap_width", 38)
    if show_values:
        plot.has_data_labels = True
        if kind == "line":
            plot.data_labels.position = XL_DATA_LABEL_POSITION.ABOVE
        elif is_stacked:
            plot.data_labels.position = XL_DATA_LABEL_POSITION.CENTER
        elif kind == "pie":
            plot.data_labels.position = XL_DATA_LABEL_POSITION.BEST_FIT
        elif kind in ("column", "bar"):
            plot.data_labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
        plot.data_labels.font.name = chart.font.name
        plot.data_labels.font.size = chart.font.size
        plot.data_labels.font.color.rgb = ink
        plot.data_labels.font.bold = True
        _attach_chart_ea_font(plot.data_labels._element, chart.font.name)
        if num_fmt:
            plot.data_labels.number_format = str(num_fmt)
            plot.data_labels.number_format_is_linked = False
        if kind == "line" and spec.get("label_bg", True) is not False:
            # 折线图数据标签自动加微衬底，彻底阻断横向网格线穿字（兼容嵌套 surfaces.surface_2 与平铺 surface_2）
            fallback_lbg = "#1D1E21" if is_dark_pal else "#FDFBF7"
            default_lbg = surfaces.get("surface_2") or pal.get("surface_2") or fallback_lbg
            raw_lbg = spec.get("label_bg")
            lbg_hex = (
                str(raw_lbg).lstrip("#").upper()
                if isinstance(raw_lbg, str) and len(raw_lbg.lstrip("#")) == 6
                else str(default_lbg).lstrip("#").upper()
            )
            dlbls_el = plot.data_labels._element
            old_sp = dlbls_el.find(qn("c:spPr"))
            if old_sp is not None:
                dlbls_el.remove(old_sp)
            sp_pr = OxmlElement("c:spPr")
            sfill = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", lbg_hex)
            sfill.append(srgb)
            sp_pr.append(sfill)
            ln_el = OxmlElement("a:ln")
            ln_el.append(OxmlElement("a:noFill"))
            sp_pr.append(ln_el)
            # 按 ECMA-376 CT_DLbls 规范插在 c:txPr / c:dLblPos 之前
            anchor = dlbls_el.find(qn("c:txPr"))
            if anchor is None:
                anchor = dlbls_el.find(qn("c:dLblPos"))
            if anchor is not None:
                dlbls_el.insert(list(dlbls_el).index(anchor), sp_pr)
            else:
                dlbls_el.append(sp_pr)
        # 两条始终分离的折线把数值放在各自外侧，缺测或交叉时保留原布局。
        if paired and layout == "keep":
            from copy import deepcopy
            for lower, upper in ((0, 1), (1, 0)):
                a, b = spec["series"][lower]["values"], spec["series"][upper]["values"]
                if len(a) and all(x is not None and y is not None and x < y for x, y in zip(a, b)):
                    for idx, series in enumerate(plot.series):
                        labels = series.data_labels
                        labels._element[:] = [deepcopy(node) for node in plot.data_labels._element]
                        if idx == lower:
                            labels.position = XL_DATA_LABEL_POSITION.BELOW
                    break
    # 出版级多系列色阶：主系列忠实承接品牌强调色，其余系列采用 OKLCH 跨色相/退后灰和谐色阶
    pal_chart_series = list(pal.get("chart_series") or [])
    if pal_chart_series:
        series_defaults = [default_series_color, *pal_chart_series[1:]]
    else:
        accent_scale = pal.get("accent_scale") if isinstance(pal.get("accent_scale"), dict) else {}
        scale_extra = [accent_scale[step] for step in ("300", "700", "200", "800") if accent_scale.get(step)]
        fallback_extra = scale_extra or ["#4F7CAC", "#C67B30", "#2F6F62", "#8F3A4B"]
        series_defaults = [default_series_color, muted_series_color, *fallback_extra]

    # 支持 highlight_series（按索引或系列名称聚焦主角，未高亮系列自动退为低饱和灰）
    hi_raw = spec.get("highlight_series")
    hi_indices: set[int] | None = None
    if hi_raw is not None:
        hi_items = hi_raw if isinstance(hi_raw, (list, tuple, set)) else [hi_raw]
        hi_indices = set()
        for item in hi_items:
            if isinstance(item, int):
                hi_indices.add(item)
            elif isinstance(item, str):
                for idx_s, s_obj in enumerate(spec["series"]):
                    if str(s_obj.get("name")) == item:
                        hi_indices.add(idx_s)

    marker_ring_hex = str(
        surfaces.get("surface_1") or pal.get("surface_1") or ("#151311" if is_dark_pal else "#FFFFFF")
    ).lstrip("#").upper()

    for s_idx, (style, series) in enumerate(zip(spec["series"], plot.series)):
        is_muted = hi_indices is not None and s_idx not in hi_indices
        fallback_s_color = (
            muted_series_color if is_muted else series_defaults[s_idx % len(series_defaults)]
        )
        hex_str = str(style.get("color", fallback_s_color)).lstrip("#").upper()
        color = RGBColor.from_string(hex_str)
        if kind == "line":
            default_lw = 2.0 if is_muted else 3.2
            series.format.line.color.rgb = color
            series.format.line.width = Pt(float(style.get("line_width_pt", spec.get("line_width_pt", default_lw))))
            try:
                # 灰度投影时仍能凭点形对应图例；底色 1.5pt 外描边让圆点呈现精密仪表铆钉感
                markers = (XL_MARKER_STYLE.CIRCLE, XL_MARKER_STYLE.SQUARE,
                           XL_MARKER_STYLE.TRIANGLE, XL_MARKER_STYLE.DIAMOND)
                series.marker.style = markers[s_idx % len(markers)]
                series.marker.size = int(style.get("marker_size", spec.get("marker_size", 8)))
                series.marker.format.fill.solid()
                series.marker.format.fill.fore_color.rgb = color
                series.marker.format.line.color.rgb = RGBColor.from_string(marker_ring_hex)
                series.marker.format.line.width = Pt(1.5)
            except Exception:
                pass
        elif kind == "area":
            # 面积图纵向渐变半透明衰减（顶部 32% → 底部 4%），透出虚线网格而不糊成死实色块
            sp_pr = series._element.find(qn("c:spPr"))
            if sp_pr is None:
                sp_pr = OxmlElement("c:spPr")
                series._element.append(sp_pr)
            for old_tag in ("a:solidFill", "a:gradFill", "a:noFill"):
                old_el = sp_pr.find(qn(old_tag))
                if old_el is not None:
                    sp_pr.remove(old_el)
            gfill = OxmlElement("a:gradFill")
            gs_lst = OxmlElement("a:gsLst")
            for pos, alpha_v in (("0", "32000"), ("100000", "4000")):
                gs = OxmlElement("a:gs")
                gs.set("pos", pos)
                srgb = OxmlElement("a:srgbClr")
                srgb.set("val", hex_str)
                al = OxmlElement("a:alpha")
                al.set("val", alpha_v)
                srgb.append(al)
                gs.append(srgb)
                gs_lst.append(gs)
            gfill.append(gs_lst)
            lin = OxmlElement("a:lin")
            lin.set("ang", "5400000")
            lin.set("scaled", "1")
            gfill.append(lin)
            sp_pr.insert(0, gfill)
            series.format.line.color.rgb = color
            series.format.line.width = Pt(float(style.get("line_width_pt", spec.get("line_width_pt", 2.0))))
        else:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = color
        if is_radial and not (style.get("color") and style.get("point_colors")):
            for p_idx, pt_obj in enumerate(series.points):
                pt_fill = pt_obj.format.fill
                pt_fill.solid()
                pt_fill.fore_color.rgb = RGBColor.from_string(
                    series_defaults[p_idx % len(series_defaults)].lstrip("#")
                )
        for index, hex_color in style.get("point_colors", {}).items():
            pt_obj = series.points[int(index)]
            fill = pt_obj.format.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor.from_string(hex_color.lstrip("#"))
            if style.get("highlight_point_labels", False) and show_values:
                try:
                    pt_obj.data_label.font.color.rgb = RGBColor.from_string(hex_color.lstrip("#"))
                    pt_obj.data_label.font.bold = True
                except Exception:
                    pass

    if layout == "split":
        from native_charts import split_labels
        split_labels(chart, spec, frame.height.pt, frame.width.pt)
    elif layout == "table":
        from native_charts import add_reading_table
        base = surfaces.get("surface_1") or pal.get("surface_1") or "#FFFFFF"
        header_bg = surfaces.get("surface_3") or surfaces.get("surface_2") or base
        add_reading_table(
            slide, frame, spec, ink, spec.get("table_bg") or base,
            accent_hex=default_series_color,
            header_bg=header_bg,
            hairline_hex=grid_hex,
        )


def _lookup_slot_box(
    slot_map: dict,
    raw_slot: str | None,
    default_key: str | None,
    canvas: tuple[float, float],
    *,
    min_w: float,
    min_h: float,
    label: str,
) -> list[float]:
    cw, ch = float(canvas[0]), float(canvas[1])
    candidates: list[str] = []
    if raw_slot:
        s = str(raw_slot).strip()
        if s:
            candidates.extend((s, f"slot:{s}", f"#{s.lstrip('#')}"))
    if default_key:
        candidates.append(default_key)
    hit = None
    for key in candidates:
        val = slot_map.get(key)
        if isinstance(val, dict) and all(k in val for k in ("x", "y", "w", "h")):
            hit = val
            break
    if hit is None:
        raise ValueError(f"{label} 省略了 box，且在页面 DOM 中未找到匹配槽位（尝试：{', '.join(candidates)}）。")
    x = max(0.0, float(hit["x"]))
    y = max(0.0, float(hit["y"]))
    w = min(cw - x, float(hit["w"]))
    h = min(ch - y, float(hit["h"]))
    if w < min_w or h < min_h:
        raise ValueError(f"{label} 解析到的槽位尺寸过小（{w:.1f}×{h:.1f}px，需至少 {min_w:.0f}×{min_h:.0f}px）。")
    return [round(x, 2), round(y, 2), round(w, 2), round(h, 2)]


def resolve_slot_boxes(meta: dict, compiled_slides: list[dict], canvas: tuple[float, float]) -> dict:
    """用 Chromium 实测的 DOM Slot 坐标回填缺省 box（不修改原始 meta）。"""
    resolved = copy.deepcopy(meta)
    slides = resolved.get("slides") or []
    for idx, entry in enumerate(slides):
        slot_map = (compiled_slides[idx].get("slots") or {}) if idx < len(compiled_slides) else {}
        page_no = idx + 1
        for chart in entry.get("charts") or []:
            if chart.get("box") is None:
                cid = str(chart.get("id") or "")
                chart["box"] = _lookup_slot_box(
                    slot_map, chart.get("slot"), f"chart:{cid}" if cid else None,
                    canvas, min_w=120.0, min_h=90.0, label=f"第 {page_no} 页图表 {cid}",
                )
        for diag in entry.get("diagrams") or []:
            if diag.get("box") is None:
                did = str(diag.get("id") or "")
                diag["box"] = _lookup_slot_box(
                    slot_map, diag.get("slot"), f"diagram:{did}" if did else None,
                    canvas, min_w=160.0, min_h=120.0, label=f"第 {page_no} 页图解 {did}",
                )
        for adv in entry.get("advanced_charts") or []:
            if adv.get("box") is None:
                cid = str(adv.get("id") or "")
                adv["box"] = _lookup_slot_box(
                    slot_map, adv.get("slot"), f"advchart:{cid}" if cid else None,
                    canvas, min_w=160.0, min_h=120.0, label=f"第 {page_no} 页高阶图表 {cid}",
                )
        for mb in entry.get("math_blocks") or []:
            if mb.get("box") is None:
                mid = str(mb.get("id") or "")
                mb["box"] = _lookup_slot_box(
                    slot_map, mb.get("slot"), f"math:{mid}" if mid else None,
                    canvas, min_w=120.0, min_h=60.0, label=f"第 {page_no} 页公式 {mid}",
                )
        for cb in entry.get("code_blocks") or []:
            if cb.get("box") is None:
                cid = str(cb.get("id") or "")
                cb["box"] = _lookup_slot_box(
                    slot_map, cb.get("slot"), f"code:{cid}" if cid else None,
                    canvas, min_w=180.0, min_h=100.0, label=f"第 {page_no} 页代码块 {cid}",
                )
        for layer in entry.get("motion_layers") or []:
            if isinstance(layer, dict) and layer.get("slot") and layer.get("box") is None:
                kind = str(layer.get("type") or "layer")
                layer["box"] = _lookup_slot_box(
                    slot_map, layer.get("slot"), None,
                    canvas, min_w=80.0, min_h=80.0, label=f"第 {page_no} 页动效层 {kind}",
                )
    return resolved


def _ensure_scripts_path() -> None:
    scripts_dir = str(SKILL / "scripts")
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)


def resolve_slide_palette(entry: dict, deck_palette: dict) -> dict:
    """按单页氛围色板或单页底色明暗自适应解析当页色板（HTML 预览与 PPTX 端共用，消除深浅混排撕裂）。"""
    _ensure_scripts_path()
    from motion_kit.palette import CURATED_PALETTES, build_aesthetic_palette, wcag_luminance

    if not isinstance(entry, dict):
        return deck_palette
    pal_name = str(entry.get("palette") or "").strip().lower()
    if pal_name and pal_name in CURATED_PALETTES:
        cfg = CURATED_PALETTES[pal_name]
        return build_aesthetic_palette(cfg["accent"], cfg["polarity"], cfg["bg"])
    slide_bg = str(entry.get("bg") or "").strip()
    if re.fullmatch(r"#?[0-9A-Fa-f]{6}", slide_bg):
        bg_hex = slide_bg if slide_bg.startswith("#") else f"#{slide_bg}"
        slide_pol = "light" if wcag_luminance(bg_hex) >= 0.40 else "dark"
        if slide_pol != str(deck_palette.get("polarity") or "light"):
            accent_hex = str(deck_palette.get("accent") or "#B84A27")
            return build_aesthetic_palette(accent_hex, slide_pol, bg_hex)
    return deck_palette


def _build_slide_palettes_map(meta: dict, deck_palette: dict) -> dict[int, dict]:
    return {
        page: resolve_slide_palette(row, deck_palette)
        for page, row in enumerate(meta.get("slides") or [], 1)
    }


def add_editable_details(
    path: Path,
    meta: dict,
    deck_dir: Path | None = None,
    *,
    bindings=(),
    review_refs=(),
    template_used: bool = False,
    font_profile: str | None = None,
) -> None:
    from html_to_pptx import EMU_PER_PX, map_fonts
    from pptx import Presentation

    pptx = Presentation(path)
    slides = meta["slides"]
    if len(pptx.slides) != len(slides):
        raise ValueError(f"PPTX 有 {len(pptx.slides)} 页，项目清单有 {len(slides)} 页。")
    canvas = None if template_used else meta.get("canvas")
    if canvas is None:
        canvas = (pptx.slide_width / EMU_PER_PX, pptx.slide_height / EMU_PER_PX)
    width, height = canvas
    if width <= 0 or height <= 0:
        raise ValueError("画布宽高必须为正数。")
    px, py = pptx.slide_width / width, pptx.slide_height / height
    _ensure_scripts_path()
    from motion_kit.palette import load_deck_palette

    deck_palette = load_deck_palette(deck_dir or path.parent.parent)
    if not template_used:
        try:
            from ooxml_theme import apply_ooxml_theme

            eff_profile = font_profile or (
                "windows" if sys.platform == "win32" else ("macos" if sys.platform == "darwin" else "cross-platform")
            )
            latin_f, ea_f, _ = map_fonts("", 400, font_profile=eff_profile)
            apply_ooxml_theme(pptx, deck_palette, latin_font=latin_f, ea_font=ea_f)
        except (ImportError, OSError, ValueError) as exc:
            print(f"yf-PPT 主题写入提示：{exc}", file=sys.stderr)
    from text_review import set_title
    has_diagrams = any(entry.get("diagrams") for entry in slides)
    if has_diagrams:
        from native_diagrams import add_native_diagram
    has_adv_charts = any(entry.get("advanced_charts") for entry in slides)
    if has_adv_charts:
        from advanced_charts import add_advanced_chart
    has_math = any(entry.get("math_blocks") for entry in slides)
    has_code = any(entry.get("code_blocks") for entry in slides)
    if has_math or has_code:
        from native_math_code import add_native_code_block, add_native_math_block
    def _check_box(item: dict, kind_label: str) -> None:
        item_id = str(item.get("id") or "").strip()
        if not item_id:
            raise ValueError(f"{kind_label}缺少 id。")
        box = item.get("box")
        if not isinstance(box, (list, tuple)) or len(box) != 4:
            raise ValueError(f"{kind_label} {item_id} 缺少合法 box 坐标。")
        bx, by, bw, bh = [float(v) for v in box]
        if bw <= 0 or bh <= 0 or bx < -1.0 or by < -1.0 or bx + bw > width + 1.0 or by + bh > height + 1.0:
            raise ValueError(f"{kind_label}超出画布：{item_id}")

    for slide, entry in zip(pptx.slides, slides):
        set_title(slide, entry.get("title"))
        slide_pal = resolve_slide_palette(entry, deck_palette)
        for chart in entry.get("charts", []):
            _check_box(chart, "图表")
            pptx_chart(slide, chart, px, py, palette=slide_pal)
        for adv in entry.get("advanced_charts", []):
            _check_box(adv, "高阶图表")
            add_advanced_chart(slide, adv, px, py, palette=slide_pal)
        for diag in entry.get("diagrams", []):
            _check_box(diag, "图解")
            add_native_diagram(slide, diag, px, py, palette=slide_pal)
        for mb in entry.get("math_blocks", []):
            _check_box(mb, "公式")
            add_native_math_block(slide, mb, px, py, palette=slide_pal)
        for cb in entry.get("code_blocks", []):
            _check_box(cb, "代码块")
            add_native_code_block(slide, cb, px, py, palette=slide_pal)
        from handout import format_speaker_notes_text

        notes = format_speaker_notes_text(entry)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
    if any(entry.get("motion_layers") for entry in slides):
        _ensure_scripts_path()
        from motion_kit import apply_deck_motion_layers

        apply_deck_motion_layers(pptx, meta, deck_dir or path.parent.parent)
    if bindings:
        from native_charts import bind_values
        bind_values(pptx, bindings)
    if review_refs:
        from native_charts import bind_review_sources
        bind_review_sources(pptx, review_refs)
    pptx.save(path)


def _normalize_out_name(raw: str | None) -> str:
    name = Path(raw or "deck.pptx").name.strip() or "deck.pptx"
    if not name.lower().endswith(".pptx"):
        name += ".pptx"
    return name


def _resolve_preview_pptx_name(deck: Path, explicit_name: str | None) -> tuple[str, str]:
    """解析预览目标 PPTX 文件名，并在内部指针文件为空值/损坏时安全回退且给出提示。"""
    if explicit_name:
        return _normalize_out_name(explicit_name), ""
    pointer = deck / "dist" / LATEST_PPTX_POINTER
    if pointer.is_file():
        try:
            data = json.loads(pointer.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return "deck.pptx", "最近导出记录已损坏，已回退校验默认文件。"
        if not isinstance(data, dict) or not isinstance(data.get("name"), str) or not data["name"].strip():
            return "deck.pptx", "最近导出记录格式无效，已回退校验默认文件。"
        cand = _normalize_out_name(data["name"])
        if (deck / "dist" / cand).is_file():
            return cand, ""
        return "deck.pptx", f"最近导出记录指向的文件缺失（{cand}），已回退校验默认文件。"
    return "deck.pptx", ""


def _motion_layer_asset_fingerprints(meta: dict, deck_dir: Path | None) -> list[list[str]]:
    """汇总所有 motion_layers 实际引用的本地图片路径与内容摘要（同文件仅哈希一次）。"""
    if deck_dir is None:
        return []
    if not any(entry.get("motion_layers") for entry in (meta.get("slides") or [])):
        return []
    sys.path.insert(0, str(SKILL / "scripts"))
    from motion_kit import collect_motion_layer_asset_paths

    fingerprints: list[list[str]] = []
    for norm_key, resolved in collect_motion_layer_asset_paths(meta, deck_dir):
        if resolved.is_file():
            digest = _sha256_file(resolved)
        else:
            digest = "__MISSING__"
        fingerprints.append([norm_key, digest])
    return fingerprints


def pptx_input_digest(
    bundled: bytes,
    meta: dict,
    deck_dir: Path | None = None,
    *,
    template_path: Path | None = None,
    template_layout: str | None = None,
) -> str:
    digest = hashlib.sha256(bundled)
    # 纳入实际参与尾页智能路由、动效染色与动效图层图片内容的全部输入，避免改标题或同名换图后预览仍提供旧稿
    annotations = [
        {k: row.get(k) for k in ("title", "notes", "sources", "charts", "diagrams", "motion_layers", "shadow_tint")}
        for row in meta["slides"]
    ]
    asset_fps = _motion_layer_asset_fingerprints(meta, deck_dir)
    digest.update(b"\0")
    digest.update(
        json.dumps(
            [meta.get("title"), meta.get("canvas"), meta.get("shadow_tint"), annotations, asset_fps],
            sort_keys=True,
        ).encode("utf-8")
    )
    tpl_raw = template_path or (
        ((deck_dir / str(meta["template"])).resolve() if deck_dir is not None else Path(str(meta["template"])))
        if meta.get("template")
        else None
    )
    if any(row.get(k) for row in meta["slides"] for k in ("advanced_charts", "math_blocks", "code_blocks")):
        extra_v3 = [
            {k: row.get(k) for k in ("advanced_charts", "math_blocks", "code_blocks") if row.get(k)}
            for row in meta["slides"]
        ]
        digest.update(b"\0V3:")
        digest.update(json.dumps(extra_v3, sort_keys=True).encode("utf-8"))
    if tpl_raw is not None:
        tpl_fp = _sha256_file(tpl_raw) if tpl_raw.is_file() else "__MISSING_TEMPLATE__"
        eff_layout = template_layout if template_layout is not None else (meta.get("template_layout") or "")
        digest.update(b"\0TPL:")
        digest.update(f"{tpl_fp}|{eff_layout}".encode("utf-8"))
    return digest.hexdigest()


def pptx_receipt_path(path: Path) -> Path:
    """PPTX 回执采用保留 .pptx 的双后缀（如 images.pptx.yf.json），避免与同名 images.zip 互覆。"""
    return path.with_name(f"{path.name}.yf.json")


def _load_pptx_receipt(path: Path) -> dict | None:
    """读取 PPTX 回执：优先读 <name>.pptx.yf.json，按 input/output 特征兼容读取旧版 .yf.json。"""
    candidates = [pptx_receipt_path(path)]
    legacy = path.with_suffix(".yf.json")
    if legacy != candidates[0]:
        candidates.append(legacy)
    for cand in candidates:
        if not cand.is_file():
            continue
        try:
            data = json.loads(cand.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if (
            isinstance(data, dict)
            and isinstance(data.get("input"), str)
            and isinstance(data.get("output"), str)
            and "zip_sha256" not in data
        ):
            return data
    return None


def _current_images_zip(
    deck: Path,
    meta: dict,
    ratio: str,
    *,
    ref_info: dict | None = None,
) -> tuple[bool, bool]:
    """核验 dist/images.zip 是否与当前有序参考图清单、画幅及文件内容完全一致（纯标准库，零 Pillow 依赖）。"""
    zip_path = deck / "dist/images.zip"
    if not zip_path.is_file():
        return False, False
    from export_images import (
        compute_images_input_digest,
        inspect_deck_reference_images,
        load_zip_receipt,
        normalize_ratio,
    )

    receipt, _ = load_zip_receipt(zip_path)
    if receipt is None:
        return True, False
    try:
        if receipt.get("zip_sha256") != _sha256_file(zip_path):
            return True, False
    except OSError:
        return True, False

    try:
        norm_ratio = normalize_ratio(ratio)
    except ValueError:
        # 当前画幅非标准组图画幅，无法与历史组图匹配时保守隐藏旧链接
        return True, False

    info = ref_info if ref_info is not None else inspect_deck_reference_images(deck, meta=meta)

    # 预览台只能把当前完整页序的压缩包列为整稿，包括显式选择的图片。
    if info["has_reference_intent"]:
        if not info["complete"]:
            return True, False
        items = [
            (p.resolve().relative_to(deck).as_posix(), _sha256_file(p))
            for p in info["paths"]
        ]
        expected_digest = compute_images_input_digest(norm_ratio, items)
        return True, receipt.get("input_digest") == expected_digest

    # 2. 自选 --inputs 或无标准参考图目录时：按当前画幅与有序输入重算 input_digest（画幅变更立即失效旧包）
    recorded = receipt.get("inputs")
    if not isinstance(recorded, list) or not recorded:
        return True, False
    # 没有标准参考图时仍然要求页数匹配。
    if info["mode"] == "manifest" and info["expected_count"] != len(recorded):
        return True, False
    rebuilt_items: list[tuple[str, str]] = []
    for row in recorded:
        if not isinstance(row, dict) or not isinstance(row.get("path"), str) or not isinstance(row.get("sha256"), str):
            return True, False
        cand = (deck / row["path"]).resolve()
        if not cand.is_file():
            return True, False
        actual_sha = _sha256_file(cand)
        if actual_sha != row["sha256"]:
            return True, False
        rebuilt_items.append((row["path"], actual_sha))
    expected_digest = compute_images_input_digest(norm_ratio, rebuilt_items)
    return True, receipt.get("input_digest") == expected_digest


def _rmtree_safe(path: Path) -> None:
    """Windows 下 shutil.copy2 会继承只读属性，删除临时备份目录前先解除只读位。"""
    def _clear_readonly(func, p, _exc):
        try:
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
            func(p)
        except OSError:
            pass

    if sys.version_info >= (3, 12):
        shutil.rmtree(path, onexc=_clear_readonly)
    else:
        shutil.rmtree(path, onerror=_clear_readonly)


def _atomic_commit_files(
    dist: Path,
    replacements: list[tuple[Path, Path]],
    removals: list[Path],
) -> None:
    """事务化提交成品与预览文件集；回滚遇二次故障时保留备份与恢复映射清单并抛出完整异常。"""
    backup = dist / f"yf-backup-{uuid4().hex}"
    backup.mkdir(mode=0o777 if sys.platform == "win32" else 0o700)
    snapshots: dict[Path, Path | None] = {}
    committed: list[Path] = []
    bak_seq = 0
    keep_backup = False

    def _snapshot(dst: Path) -> None:
        nonlocal bak_seq
        if dst in snapshots:
            return
        if dst.is_file():
            bak_seq += 1
            bak_file = backup / f"bak-{bak_seq}-{dst.name}"
            shutil.copy2(dst, bak_file)
            snapshots[dst] = bak_file
        else:
            snapshots[dst] = None

    try:
        for src, dst in replacements:
            dst.parent.mkdir(parents=True, exist_ok=True)
            _snapshot(dst)
            src.replace(dst)
            committed.append(dst)
        for dst in removals:
            if dst.is_file():
                _snapshot(dst)
                dst.unlink()
                committed.append(dst)
    except Exception as primary_exc:
        rollback_errors: list[str] = []
        for dst in reversed(committed):
            bak = snapshots.get(dst)
            try:
                if bak is not None and bak.is_file():
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(bak, dst)
                else:
                    dst.unlink(missing_ok=True)
            except OSError as rb_exc:
                rollback_errors.append(f"{dst} ({rb_exc})")
        if rollback_errors:
            keep_backup = True
            try:
                manifest = {
                    "primary_error": str(primary_exc),
                    "rollback_errors": rollback_errors,
                    "backups": [
                        {"target": str(d), "backup": str(b) if b is not None else None}
                        for d, b in snapshots.items()
                    ],
                }
                (backup / "recovery-manifest.json").write_text(
                    json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
                )
            except OSError:
                pass
            raise RuntimeError(
                f"提交失败（{primary_exc}），且部分文件回滚失败（{'; '.join(rollback_errors)}）；"
                f"原始备份已完整保留于：{backup}"
            ) from primary_exc
        raise
    finally:
        if not keep_backup and backup.exists():
            _rmtree_safe(backup)


def _current_pptx_sha256(path: Path, input_digest: str | None) -> str:
    if input_digest is None or not path.is_file():
        return ""
    receipt = _load_pptx_receipt(path)
    if receipt is None or receipt.get("input") != input_digest:
        return ""
    try:
        digest = _sha256_file(path)
        return digest if receipt.get("output") == digest else ""
    except OSError:
        return ""


def current_pptx(path: Path, input_digest: str | None) -> bool:
    return bool(_current_pptx_sha256(path, input_digest))


def _render_review_html(
    deck: Path,
    meta: dict,
    entry: Path,
    bundled: bytes | None,
    *,
    ratio: str,
    html_only: bool,
    pptx_name: str | None = None,
    staged_state: dict | None = None,
) -> str:
    def url(rel: str) -> str:
        path = (deck / rel).resolve()
        if not path.is_file() or not path.is_relative_to(deck):
            return ""
        return quote(path.relative_to(deck).as_posix())

    def shot(kind: str, number: int, origin: Path | None) -> str:
        rel = f"verify/shots/{kind}-s{number}.png"
        location = url(rel)
        if origin is not None and location and (deck / rel).stat().st_mtime_ns >= origin.stat().st_mtime_ns:
            return location
        return ""

    staged = staged_state or {}
    preview = entry.with_name(".yf-preview.html") if bundled is not None else None
    html_path = deck / "dist/deck.html"
    if staged.get("exported_pptx_name"):
        resolved_pptx_name, pointer_notice = str(staged["exported_pptx_name"]), ""
    else:
        resolved_pptx_name, pointer_notice = _resolve_preview_pptx_name(deck, pptx_name)
    pptx_rel = f"dist/{resolved_pptx_name}"
    pptx_path = deck / pptx_rel

    if staged.get("html_committed"):
        html = quote("dist/deck.html")
    else:
        html = url("dist/deck.html") if bundled is not None and html_path.is_file() and html_path.read_bytes() == bundled else ""

    pptx = ""
    pptx_sha256 = ""
    if not html_only and staged.get("pptx_committed"):
        pptx = quote(pptx_rel)
        pptx_sha256 = str(staged.get("pptx_sha256") or "")
    elif not html_only and bundled is not None:
        pptx_sha256 = _current_pptx_sha256(pptx_path, pptx_input_digest(bundled, meta, deck))
        if pptx_sha256:
            pptx = url(pptx_rel)

    from export_images import inspect_deck_reference_images

    ref_info = inspect_deck_reference_images(deck, meta=meta)
    has_images_zip, images_current = _current_images_zip(deck, meta, ratio, ref_info=ref_info)
    images = url("dist/images.zip") if images_current else ""
    pending = []
    if (html_path.is_file() or staged.get("html_committed")) and not html:
        pending.append("HTML")
    if has_images_zip and not images:
        pending.append("组图")
    if not html_only and (pptx_path.is_file() or staged.get("pptx_committed")) and not pptx:
        pending.append("PPTX")
    notices = []
    if pointer_notice:
        notices.append(pointer_notice)
    if pending:
        notices.append(f"{'、'.join(pending)} 待重新导出。历史成品仍保存在 dist 目录。")

    preview_origin = staged.get("preview_origin") or preview
    pptx_origin = staged.get("pptx_origin") or (pptx_path if pptx else None)
    manifest_slots = ref_info["slots"] if ref_info["mode"] == "manifest" else []
    slides = []
    for i, item in enumerate(meta["slides"], 1):
        slot_path = manifest_slots[i - 1]["path"] if (i - 1) < len(manifest_slots) else None
        ref_rel = slot_path.relative_to(deck).as_posix() if (slot_path is not None and slot_path.is_relative_to(deck)) else ""
        slides.append({
            "title": item["title"], "reference": url(ref_rel) if ref_rel else "",
            "htmlShot": shot("html", i, preview_origin),
            "pptxShot": shot("pptx", i, pptx_origin if pptx else None),
            "sources": item.get("sources", []),
        })
    covers = [{"label": c["label"], "image": url(c["image"])} for c in meta.get("covers", [])]
    entry_url = quote("web/.yf-preview.html") if (preview and (staged.get("preview_committed") or preview.is_file())) else ""
    model = {
        "title": meta["title"], "ratio": ratio, "slides": slides, "covers": covers,
        "chosen": meta.get("chosen_cover", 0), "entry": entry_url,
        "source": url(entry.relative_to(deck).as_posix()),
        "html": html, "pptx": pptx, "pptxSha256": pptx_sha256, "images": images,
        "exportNotice": " ".join(notices),
    }
    safe_json = json.dumps(model, ensure_ascii=False).replace("<", "\\u003c")
    template = (SKILL / "assets" / "review.html").read_text(encoding="utf-8")
    return template.replace("__PROJECT_JSON__", safe_json, 1)


def review(
    deck: Path,
    meta: dict,
    entry: Path,
    bundled: bytes | None,
    *,
    ratio: str,
    html_only: bool,
    pptx_name: str | None = None,
) -> None:
    rendered = _render_review_html(deck, meta, entry, bundled, ratio=ratio, html_only=html_only, pptx_name=pptx_name)
    (deck / "review.html").write_text(rendered, encoding="utf-8")


@contextmanager
def export_stage(dist: Path):
    # Windows 的 0o700 会屏蔽工作区沙箱的继承权限，暂存目录沿用 dist 的权限。
    stage = dist / f"yf-export-{uuid4().hex}"
    stage.mkdir(mode=0o777 if sys.platform == "win32" else 0o700)
    try:
        yield stage
    finally:
        _rmtree_safe(stage)


def parse_only_slides_spec(raw: str | None, total_slides: int) -> set[int]:
    """解析 --only-slides 参数（如 '3,7' 或 '2-4'），校验边界并返回 1-based 页码集合。"""
    if not raw or not str(raw).strip():
        return set()
    selected: set[int] = set()
    for part in str(raw).split(","):
        tok = part.strip()
        if not tok:
            continue
        if "-" in tok:
            bounds = tok.split("-", 1)
            if not (bounds[0].strip().isdigit() and bounds[1].strip().isdigit()):
                raise ValueError(f"非法 --only-slides 范围：{tok!r}")
            a, b = int(bounds[0].strip()), int(bounds[1].strip())
            if a < 1 or b < a or b > total_slides:
                raise ValueError(f"--only-slides 范围越界：{tok!r}（有效页码 1..{total_slides}）")
            selected.update(range(a, b + 1))
        else:
            if not tok.isdigit():
                raise ValueError(f"非法 --only-slides 页码：{tok!r}")
            n = int(tok)
            if n < 1 or n > total_slides:
                raise ValueError(f"--only-slides 页码越界：{n}（有效页码 1..{total_slides}）")
            selected.add(n)
    return selected


_STAGE_META_SCRIPT_RE = re.compile(
    r'<script\b[^>]*\bid=["\']yf-stage-meta["\'][^>]*>.*?</script>', re.I | re.S
)


def _inject_stage_meta_json(html_text: str, meta: dict) -> str:
    """仅向含 deck_shell 演讲台的页面注入防 XSS 的 JSON 元数据，不污染无壳静态 HTML。"""
    if 'id="deck-stage"' not in html_text and "yf-presenter-drawer" not in html_text:
        return html_text
    _ensure_scripts_path()
    from handout import normalize_slide_notes

    slides_payload: list[dict] = []
    for idx, row in enumerate(meta.get("slides") or [], 1):
        norm = normalize_slide_notes(row)
        layers = []
        for lyr in row.get("motion_layers") or []:
            if isinstance(lyr, dict):
                ltype = str(lyr.get("type") or "")
                kind = str(lyr.get("kind") or lyr.get("mode") or "")
                layers.append(f"{ltype}:{kind}" if kind else ltype)
        slides_payload.append({
            "slide_id": str(row.get("slide_id") or row.get("id") or f"slide-{idx:02d}"),
            "title": str(row.get("title") or ""),
            "notes": norm["talk"],
            "duration_sec": norm["duration_sec"],
            "cue": norm["cue"],
            "qa": norm["qa"],
            "motion_summary": [x for x in layers if x],
        })
    safe_json = json.dumps({"slides": slides_payload}, ensure_ascii=False).replace("<", "\\u003c")
    tag = f'<script type="application/json" id="yf-stage-meta">{safe_json}</script>'
    if _STAGE_META_SCRIPT_RE.search(html_text):
        return _STAGE_META_SCRIPT_RE.sub(lambda _: tag, html_text, count=1)
    body_end = re.search(r"</body\s*>", html_text, re.I)
    if body_end:
        return html_text[: body_end.start()] + tag + "\n" + html_text[body_end.start() :]
    return html_text + "\n" + tag


def export_html_to_pdf(
    html_path: Path,
    pdf_path: Path,
    *,
    width: int = 1920,
    height: int = 1080,
) -> Path:
    """零额外依赖：复用现有无头 Chromium 将单文件 deck.html 按精确画布尺寸打印为印刷级 PDF。"""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise RuntimeError("导出 PDF 需要 Playwright Chromium 运行时，请先安装 playwright。") from exc
    from _runtime_utils import launch_chromium

    w = max(320, int(width))
    h = max(240, int(height))
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        browser = launch_chromium(pw, headless=True)
        try:
            page = browser.new_page(viewport={"width": w, "height": h})
            page.goto(html_path.resolve().as_uri(), wait_until="load", timeout=30000)
            page.evaluate(
                "() => Promise.resolve(document.fonts && document.fonts.ready)"
                ".then(() => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r))))"
            )
            page.emulate_media(media="print")
            page.pdf(
                path=str(pdf_path),
                width=f"{w}px",
                height=f"{h}px",
                margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"},
                print_background=True,
                prefer_css_page_size=False,
            )
        finally:
            browser.close()
    if not pdf_path.is_file() or pdf_path.stat().st_size < 100:
        raise RuntimeError(f"PDF 导出失败或文件为空：{pdf_path}")
    return pdf_path


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="组装、预览、脚手架初始化或导出 yf-PPT 本地演示项目。")
    parser.add_argument("action", choices=("preview", "export", "first-draft", "scaffold", "direct", "style-preview", "ingest", "data-deck", "repair", "brand-audit"))
    parser.add_argument("deck", type=Path)
    parser.add_argument("--plan", type=Path, default=None, help="配合 scaffold：输入版式配方计划 JSON 路径")
    parser.add_argument("--brief", type=Path, default=None, help="配合 direct：输入电影导演级极简大纲 brief.json 路径")
    parser.add_argument("--media-dir", dest="media_dir", type=Path, default=None, help="配合 direct：可选原始高清素材目录")
    parser.add_argument("--style", default=None, help="配合 direct：导演风格预设（flagship-launch/cinema-dark/ink-museum/executive-editorial）")
    parser.add_argument("--build", dest="run_build", action="store_true", help="配合 direct：生成工程后直接串联 first-draft 编译成品")
    parser.add_argument("--data", type=Path, default=None, help="配合 data-deck：输入多 Sheet .xlsx、.csv/.tsv 或数据目录")
    parser.add_argument("--brand-spec", "--spec", dest="brand_spec", type=Path, default=None, help="配合 brand-audit/repair/first-draft：输入企业品牌规范 JSON 路径")
    parser.add_argument("--brand-audit-json", dest="brand_audit_json", type=Path, default=None, help="配合 repair：显式指定 brand-audit.json 路径")
    parser.add_argument("--out", dest="out_file", type=Path, default=None, help="配合 brand-audit：可选输出 JSON 报告路径")
    parser.add_argument("--strict", action="store_true", help="配合 brand-audit：严格模式（存在 warning 也视为不通过）")
    parser.add_argument("--doc", type=Path, default=None, help="配合 ingest：输入源文档路径（.md/.txt/.docx/.pdf）")
    parser.add_argument("--atmosphere", default="auto", help="配合 ingest/data-deck：视觉氛围模式（如 auto/matte-graphite/swiss-grid/apple-mist）")
    parser.add_argument("--max-slides", dest="max_slides", type=int, default=12, help="配合 ingest：最大输出页数（默认 12）")
    parser.add_argument("--title", default=None, help="配合 style-preview：覆盖封面盲选标题")
    parser.add_argument("--subtitle", default=None, help="配合 style-preview：覆盖封面盲选副标题")
    parser.add_argument("--points", default=None, help="配合 style-preview：用竖线分隔的 3 条要点微预览（如 '要点一|要点二|要点三'）")
    parser.add_argument("--overwrite", action="store_true", help="配合 scaffold/ingest：允许覆盖已有项目目录的 yf-deck.json")
    parser.add_argument("--html-only", action="store_true", help="只导出网页，或在预览台隐藏 PPTX 相关选项")
    parser.add_argument("--pdf", action="store_true", help="配合 export/first-draft：同步输出印刷级 PDF（三格式交付 PPTX+HTML+PDF）")
    parser.add_argument("--out-name", default=None, help="导出/预览目标 PPTX 文件名（默认 deck.pptx；preview 未指定时自动追踪最近导出文件）")
    parser.add_argument("--no-strict-aesthetic", action="store_true", help="首稿构建时关闭必过反 AI 味与尾页红线阻断（默认开启以与严格验收一致）")
    parser.add_argument("--template", type=Path, default=None, help="可选：官方 .pptx 模板路径，继承原母版/主题/LOGO 并在安全区原生直注")
    parser.add_argument("--template-layout", dest="template_layout", default=None, help="配合 --template 指定目标版式名称关键词")
    parser.add_argument("--only-slides", dest="only_slides", default=None, help="可选：仅增量重抽指定页（如 '3,7' 或 '2-4'，缺缓存时自动安全回退全量）")
    parser.add_argument("--review-notes", dest="review_notes", default=None, help="可选：读取 deck.html C 键导出的 review-notes.json，自动合并目标页至 --only-slides 增量重编")
    parser.add_argument("--apply-edits", dest="apply_edits", default=None, help="可选：读取 deck.html E 键导出的 text-edits.json，原子回写源码分片并联动 --only-slides 增量重编")
    parser.add_argument("--visual-audit", dest="visual_audit", action="store_true", help="配合 first-draft/repair：构建完成后自动运行本机 COM 导图与压图真像素对比度实测")
    parser.add_argument("--report", type=Path, default=None, help="配合 repair：显式指定 deck.first-draft.json 路径")
    parser.add_argument("--visual-audit-json", dest="visual_audit_json", type=Path, default=None, help="配合 repair：显式指定 visual-audit.json 或 pixel_contrast.json 路径")
    parser.add_argument("--dry-run", dest="dry_run", action="store_true", help="配合 repair：仅预演并输出 JSON 摘要，不改写分片")
    parser.add_argument("--allow-layout-tune", dest="allow_layout_tune", action="store_true", help="配合 repair/--auto-repair：允许对溢出或重叠文本执行受控缩排（不低于 28px/14pt）")
    parser.add_argument("--rebuild", action="store_true", help="配合 repair：微修后自动联动 --only-slides 增量重编 first-draft")
    parser.add_argument("--auto-repair", dest="auto_repair", action="store_true", help="配合 first-draft：首轮质检检出白名单可修项时自动执行至多 1 轮确定性微修并增量重编")
    args = parser.parse_args(argv)
    if args.action == "first-draft" and args.html_only:
        parser.error("首稿验收需要可编辑 PPTX。")
    from _runtime_utils import configure_utf8_stdio

    configure_utf8_stdio()
    deck = args.deck.resolve()
    if args.action == "scaffold":
        if args.plan is None:
            parser.error("scaffold 需要提供 --plan <plan.json>。")
        _ensure_scripts_path()
        from scene_recipes import scaffold_deck

        plan_data = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        summary = scaffold_deck(deck, plan_data, overwrite=args.overwrite)
        print(json.dumps(summary, ensure_ascii=False))
        return
    if args.action == "direct":
        if args.brief is None:
            parser.error("direct 需要提供 --brief <brief.json>。")
        _ensure_scripts_path()
        from director_engine import direct_deck

        brief_data = json.loads(args.brief.read_text(encoding="utf-8-sig"))
        summary = direct_deck(
            deck,
            brief_data,
            media_dir=args.media_dir,
            style=args.style,
            overwrite=args.overwrite,
        )
        print(json.dumps(summary, ensure_ascii=False))
        if args.run_build:
            next_argv = ["first-draft", str(deck)]
            if args.pdf:
                next_argv.append("--pdf")
            if args.visual_audit:
                next_argv.append("--visual-audit")
            if args.out_name:
                next_argv.extend(["--out-name", args.out_name])
            if args.no_strict_aesthetic:
                next_argv.append("--no-strict-aesthetic")
            main(next_argv)
        return
    if args.action == "style-preview":
        _ensure_scripts_path()
        from style_preview import build_style_preview

        pts = [x.strip() for x in args.points.split("|") if x.strip()] if args.points else None
        summary = build_style_preview(
            deck,
            title=args.title,
            subtitle=args.subtitle,
            points=pts,
            out_name=args.out_name or "style-preview.html",
        )
        print(json.dumps(summary, ensure_ascii=False))
        return
    if args.action == "ingest":
        if args.doc is None:
            parser.error("ingest 需要提供 --doc <document_path>。")
        if args.atmosphere not in ("auto", "swiss-grid"):
            parser.error("ingest 的 --atmosphere 仅支持 auto 或 swiss-grid。")
        _ensure_scripts_path()
        from ingest_doc import ingest_document_to_deck

        summary = ingest_document_to_deck(
            args.doc,
            deck,
            max_slides=args.max_slides,
            atmosphere=args.atmosphere,
            overwrite=args.overwrite,
        )
        print(json.dumps(summary, ensure_ascii=False))
        return
    if args.action == "data-deck":
        if args.data is None:
            parser.error("data-deck 需要提供 --data <workbook.xlsx|csv_dir>。")
        _ensure_scripts_path()
        from data_deck import build_data_deck

        atmo = "matte-graphite" if args.atmosphere == "auto" else args.atmosphere
        summary = build_data_deck(
            args.data,
            deck,
            title=args.title or "",
            atmosphere=atmo,
            max_slides=args.max_slides,
            overwrite=args.overwrite,
        )
        print(json.dumps(summary, ensure_ascii=False))
        return
    if args.action == "brand-audit":
        if args.brand_spec is None:
            parser.error("brand-audit 需要提供 --brand-spec <brand-spec.json>。")
        _ensure_scripts_path()
        from brand_audit import _atomic_write_json, audit_pptx_brand

        target_pptx = deck
        if target_pptx.is_dir():
            cand_name = _normalize_out_name(args.out_name) if args.out_name else "deck.pptx"
            target_pptx = target_pptx / "dist" / cand_name
        report = audit_pptx_brand(target_pptx, args.brand_spec)
        if args.out_file is not None:
            _atomic_write_json(args.out_file, report)
        print(json.dumps(report, ensure_ascii=False))
        if (args.strict and not report["ok"]) or (not args.strict and not report["passed"]):
            raise SystemExit(1)
        return
    if args.action == "repair":
        _ensure_scripts_path()
        from auto_repair import repair_deck

        pages_filter = None
        if args.only_slides:
            total_s = 999
            m_path = deck / "yf-deck.json"
            if m_path.is_file():
                try:
                    m_obj = json.loads(m_path.read_text(encoding="utf-8-sig"))
                    if isinstance(m_obj, dict) and isinstance(m_obj.get("slides"), list) and m_obj["slides"]:
                        total_s = len(m_obj["slides"])
                except (OSError, ValueError):
                    pass
            pages_filter = parse_only_slides_spec(args.only_slides, total_s)

        summary = repair_deck(
            deck,
            report_path=args.report,
            visual_audit_path=args.visual_audit_json,
            brand_audit_path=args.brand_audit_json,
            brand_spec_path=args.brand_spec,
            dry_run=args.dry_run,
            allow_layout_tune=args.allow_layout_tune,
            pages=pages_filter,
        )
        if args.rebuild and not args.dry_run and summary.get("repaired_slides"):
            rebuild_argv = [
                "first-draft",
                str(deck),
                "--only-slides",
                summary["only_slides_arg"],
            ]
            if args.out_name:
                rebuild_argv.extend(["--out-name", args.out_name])
            if args.pdf:
                rebuild_argv.append("--pdf")
            if args.visual_audit:
                rebuild_argv.append("--visual-audit")
            if args.no_strict_aesthetic:
                rebuild_argv.append("--no-strict-aesthetic")
            if args.template is not None:
                rebuild_argv.extend(["--template", str(args.template)])
            if args.template_layout:
                rebuild_argv.extend(["--template-layout", args.template_layout])
            main(rebuild_argv)
            summary["rebuilt"] = True
        else:
            summary["rebuilt"] = False
        print(json.dumps(summary, ensure_ascii=False))
        return
    applied_edit_slides: set[int] = set()
    if args.apply_edits:
        _ensure_scripts_path()
        from apply_text_edits import apply_text_edits_to_deck

        edit_res = apply_text_edits_to_deck(deck, args.apply_edits)
        applied_edit_slides |= set(edit_res.get("target_slides") or ())
        print(
            f"apply_edits: 已回写 {edit_res['applied_count']} 处至 "
            f"{len(edit_res['modified_files'])} 个文件（目标页 {edit_res['only_slides_arg'] or '无'}）"
        )
    meta = json.loads((deck / "yf-deck.json").read_text(encoding="utf-8-sig"))
    if (not isinstance(meta, dict) or not isinstance(meta.get("slides"), list)
            or not meta["slides"] or not all(isinstance(row, dict) for row in meta["slides"])):
        raise ValueError("清单 slides 需要非空的页面对象列表。")
    template_path: Path | None = None
    template_layout: str | None = args.template_layout or (str(meta.get("template_layout") or "") or None)
    raw_tpl = args.template or (meta.get("template") if meta.get("template") else None)
    if raw_tpl is not None:
        cand_tpl = Path(raw_tpl)
        if not cand_tpl.is_absolute():
            cand_tpl = (deck / cand_tpl).resolve()
        else:
            cand_tpl = cand_tpl.resolve()
        if not cand_tpl.is_file():
            raise FileNotFoundError(f"指定的官方模板不存在：{cand_tpl}")
        template_path = cand_tpl
    entry = deck / "web" / "index.html"
    parts = entry.parent / "slides"
    ratio = str(meta.get("ratio", "16:9")).strip().replace("/", ":").replace("×", "x")
    if ratio == "4:3":
        ratio = "1440x1080"
    assembled = parts.is_dir() and any(parts.iterdir())
    if assembled:
        from deck_shell import assemble_from_slides_dir

        result = assemble_from_slides_dir(parts, entry, theme_path=entry.parent / "theme.json", ratio=ratio)
        print(f"deck_shell: {result['slide_count']} 页，{entry}")
    bundled = None
    bindings = []
    chart_delivery_report: dict = {}
    prev_chart_snapshot = None
    chart_snapshot_path = deck / "dist" / ".yf-chart-snapshot.json"
    if chart_snapshot_path.is_file():
        try:
            raw_snap = json.loads(chart_snapshot_path.read_text(encoding="utf-8"))
            if isinstance(raw_snap, dict):
                prev_chart_snapshot = raw_snap
        except (OSError, ValueError):
            prev_chart_snapshot = None
    if entry.is_file():
        source = entry.read_text(encoding="utf-8")
        source, bindings, chart_delivery_report = prepare_charts_with_report(
            source, meta, previous_snapshot=prev_chart_snapshot
        )
        _ensure_scripts_path()
        deck_pal_html = None
        slide_pals_html: dict[int, dict] | None = None
        need_html_pal = (
            any(row.get("diagrams") or row.get("advanced_charts") or row.get("math_blocks") or row.get("code_blocks") for row in meta.get("slides") or [])
            or any(tok in source.lower() for tok in ("data-yf-native-diagram", "data-yf-advanced-chart", "data-yf-math", "data-yf-code"))
        )
        if need_html_pal:
            from motion_kit.palette import load_deck_palette

            deck_pal_html = load_deck_palette(deck)
            slide_pals_html = _build_slide_palettes_map(meta, deck_pal_html)
        if any(row.get("diagrams") for row in meta.get("slides") or []) or "data-yf-native-diagram" in source.lower():
            from native_diagrams import prepare_diagrams

            source, _ = prepare_diagrams(source, meta, palette=deck_pal_html, slide_palettes=slide_pals_html)
        if any(row.get("advanced_charts") for row in meta.get("slides") or []) or "data-yf-advanced-chart" in source.lower():
            from advanced_charts import prepare_advanced_charts

            source, _ = prepare_advanced_charts(source, meta, palette=deck_pal_html, slide_palettes=slide_pals_html)
        if (
            any(row.get("math_blocks") or row.get("code_blocks") for row in meta.get("slides") or [])
            or "data-yf-math" in source.lower()
            or "data-yf-code" in source.lower()
        ):
            from native_math_code import prepare_math_code_blocks

            source, _ = prepare_math_code_blocks(source, meta, palette=deck_pal_html, slide_palettes=slide_pals_html)
        source = _inject_stage_meta_json(source, meta)
        bundled = offline_html(deck, entry, source).encode("utf-8")
        canvas = CANVAS_MARKER.search(source)
        if canvas:
            ratio = canvas[1].lower()

    def stage_review(stage, replacements, **state):
        # 保留未变预览的时间戳，避免让原有截图失效。
        if bundled is not None:
            preview = entry.with_name(".yf-preview.html")
            if not preview.is_file() or preview.read_bytes() != bundled:
                origin = stage / preview.name
                origin.write_bytes(bundled)
                replacements.append((origin, preview))
                state.update(preview_committed=True, preview_origin=origin)
        staged = stage / "review.html"
        staged.write_text(_render_review_html(
            deck, meta, entry, bundled, ratio=ratio, html_only=args.html_only,
            pptx_name=args.out_name, staged_state=state,
        ), encoding="utf-8")
        replacements.append((staged, deck / "review.html"))

    if args.action in ("export", "first-draft"):
        if bundled is None:
            raise ValueError("没有可导出的网页源稿。请先完成至少一页分片。")
        dist = deck / "dist"
        dist.mkdir(exist_ok=True)
        if not args.html_only:
            existing = dist / _normalize_out_name(args.out_name)
            if existing.is_file():
                prior = _load_pptx_receipt(existing)
                if not prior or prior["output"] != _sha256_file(existing):
                    raise ValueError(f"{existing.name} 没有匹配的导出记录或已经手工修改。请使用 --out-name 另存。")
        with export_stage(dist) as tmp:
            offline = tmp / "deck.html"
            offline.write_bytes(bundled)
            receipt = None
            draft_report = None
            latest_pointer = None
            out_sha = ""
            if not args.html_only:
                output = tmp / "deck.pptx"
                charts = [chart["id"] for row in meta["slides"] for chart in row.get("charts", [])]
                adv_charts = [c["id"] for row in meta["slides"] for c in row.get("advanced_charts", [])]
                diagrams = [diag["id"] for row in meta["slides"] for diag in row.get("diagrams", [])]
                math_blocks = [m["id"] for row in meta["slides"] for m in row.get("math_blocks", [])]
                code_blocks = [c["id"] for row in meta["slides"] for c in row.get("code_blocks", [])]
                # 临时隐藏网页绘制的图表、图解、公式与代码，保留其 DOM 布局盒尺寸供原生对象精确落位。
                native_source = entry
                try:
                    if charts or adv_charts or diagrams or math_blocks or code_blocks or bindings:
                        with NamedTemporaryFile(mode="w", suffix=".html", prefix=".yf-native-", dir=entry.parent,
                                                encoding="utf-8", delete=False) as editable:
                            native_source = Path(editable.name)
                            hide = (
                                "<style>[data-yf-native-chart],[data-yf-native-chart] *,"
                                "[data-yf-advanced-chart],[data-yf-advanced-chart] *,"
                                "[data-yf-native-diagram],[data-yf-native-diagram] *,"
                                "[data-yf-math],[data-yf-math] *,"
                                "[data-yf-code],[data-yf-code] *{visibility:hidden!important}</style>"
                            )
                            head = re.search(r"</head\s*>", source, re.I)
                            index = head.start() if head else 0
                            editable.write(source[:index] + hide + source[index:])
                    from html_to_pptx import compile_html_to_pptx
                    from motion_kit.palette import load_deck_palette

                    deck_pal = load_deck_palette(deck)
                    only_slides_set = parse_only_slides_spec(args.only_slides, len(meta["slides"]))
                    if applied_edit_slides:
                        only_slides_set |= applied_edit_slides
                    if args.review_notes:
                        from review_notes import format_review_checklist, load_review_notes
                        rn = load_review_notes(args.review_notes, total_slides=len(meta["slides"]))
                        only_slides_set |= set(rn["target_slides"])
                        print(f"review_notes: {format_review_checklist(rn)}")
                    cache_path = dist / ".yf-slide-cache.json"
                    cached_manifest = None
                    if only_slides_set:
                        # 自动扩展相邻页保障 Morph 联动一致性；无有效缓存则安全回退全量
                        expanded = set(only_slides_set)
                        for pno in list(only_slides_set):
                            if pno > 1:
                                expanded.add(pno - 1)
                            if pno < len(meta["slides"]):
                                expanded.add(pno + 1)
                        only_slides_set = expanded
                        if cache_path.is_file():
                            try:
                                raw_c = json.loads(cache_path.read_text(encoding="utf-8"))
                                if isinstance(raw_c, dict) and raw_c.get("manifest_version") == 1:
                                    cached_manifest = raw_c
                            except (OSError, ValueError):
                                cached_manifest = None
                        if cached_manifest is None:
                            print("yf-PPT 增量提示：未找到可用页面缓存，已自动回退全量构建。", file=sys.stderr)
                            only_slides_set = set()

                    staged_cache = tmp / ".yf-slide-cache.json"
                    compile_kwargs = {
                        "reuse_page": assembled,
                        "font_profile": "windows" if sys.platform == "win32" else (
                            "macos" if sys.platform == "darwin" else "cross-platform"
                        ),
                        "deck_palette": deck_pal,
                        "save_manifest_path": staged_cache,
                    }
                    if only_slides_set and cached_manifest is not None:
                        compile_kwargs["only_slides"] = only_slides_set
                        compile_kwargs["cached_manifest"] = cached_manifest
                    if template_path is not None:
                        compile_kwargs["template_path"] = template_path
                        if template_layout:
                            compile_kwargs["template_layout"] = template_layout
                        s_hints: dict[int, str] = {}
                        s_roles: dict[int, str] = {}
                        for pno, row in enumerate(meta.get("slides") or [], 1):
                            if row.get("layout"):
                                s_hints[pno] = str(row["layout"])
                            if row.get("role"):
                                s_roles[pno] = str(row["role"])
                        if s_hints:
                            compile_kwargs["slide_layout_hints"] = s_hints
                        if s_roles:
                            compile_kwargs["slide_roles"] = s_roles
                    result = compile_html_to_pptx(native_source, output, **compile_kwargs)
                    if not result["ok"]:
                        issues = (result.get("audit") or {}).get("issues", [])
                        raise ValueError("PPTX 结构检查未通过\n" + "\n".join(map(str, issues)))
                    res_canvas = result.get("canvas") or {}
                    slot_canvas = (
                        float(res_canvas.get("width") or (meta.get("canvas") or (1920, 1080))[0]),
                        float(res_canvas.get("height") or (meta.get("canvas") or (1920, 1080))[1]),
                    )
                    resolved_meta = resolve_slot_boxes(meta, result.get("compiled_slides") or [], slot_canvas)
                    add_editable_details(
                        output, resolved_meta, deck, bindings=bindings,
                        review_refs=chart_delivery_report.get("review_refs") or (),
                        template_used=template_path is not None,
                    )
                    if args.action == "first-draft":
                        from verify_first_draft import audit

                        outcome = audit(
                            output,
                            strict_aesthetic=not args.no_strict_aesthetic,
                            delivery_mode="template" if template_path is not None else "auto",
                        )
                        for message in outcome["quality"]["motion_review"].get("advice", ()):
                            print(f"yf-PPT 转场复核：{message}", file=sys.stderr)
                        for field in ("value_diffs", "count_checks", "stale_reviews"):
                            if chart_delivery_report.get(field):
                                outcome["quality"]["chart_integrity"][field] = chart_delivery_report[field]
                        for sr in chart_delivery_report.get("stale_reviews", ()):
                            if sr["message"] not in outcome["warnings"]:
                                outcome["warnings"].append(sr["message"])
                        if not outcome["ok"]:
                            raise ValueError("原生首稿未通过结构、转场与必过红线核验\n" + "\n".join(outcome["errors"]))
                        draft_report = tmp / "deck.first-draft.json"
                        draft_report.write_text(json.dumps(outcome, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
                    out_sha = (outcome.get("sha256") if draft_report is not None else None) or _sha256_file(output)
                    receipt = tmp / "deck.pptx.yf.json"
                    receipt.write_text(json.dumps({"type": "yf-pptx",
                                                   "input": pptx_input_digest(
                                                       bundled, meta, deck,
                                                       template_path=template_path,
                                                       template_layout=template_layout,
                                                   ),
                                                   "output": out_sha}), encoding="utf-8")
                    out_name = _normalize_out_name(args.out_name)
                    final_pptx = dist / out_name
                    latest_pointer = tmp / LATEST_PPTX_POINTER
                    latest_pointer.write_text(
                        json.dumps({"name": out_name, "sha256": out_sha}, ensure_ascii=False),
                        encoding="utf-8",
                    )
                finally:
                    if native_source != entry:
                        native_source.unlink(missing_ok=True)
            staged_chart_snapshot = None
            snap_payload = chart_delivery_report.get("snapshot")
            if isinstance(snap_payload, dict) and snap_payload.get("charts"):
                staged_chart_snapshot = tmp / ".yf-chart-snapshot.json"
                staged_chart_snapshot.write_text(
                    json.dumps(snap_payload, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
            for sr in chart_delivery_report.get("stale_reviews") or ():
                print(f"yf-PPT 改数复查提示：{sr['message']}", file=sys.stderr)
            replacements: list[tuple[Path, Path]] = []
            removals: list[Path] = []
            if receipt is not None:
                replacements.append((output, final_pptx))
            replacements.append((offline, dist / "deck.html"))
            if receipt is not None:
                replacements.append((receipt, pptx_receipt_path(final_pptx)))
            if draft_report is not None:
                replacements.append((draft_report, final_pptx.with_suffix(".first-draft.json")))
            elif receipt is not None:
                removals.append(final_pptx.with_suffix(".first-draft.json"))
            if latest_pointer is not None:
                replacements.append((latest_pointer, dist / LATEST_PPTX_POINTER))
            if staged_chart_snapshot is not None:
                replacements.append((staged_chart_snapshot, dist / ".yf-chart-snapshot.json"))
            staged_cache_file = tmp / ".yf-slide-cache.json"
            if staged_cache_file.is_file():
                replacements.append((staged_cache_file, dist / ".yf-slide-cache.json"))
            staged_pdf: Path | None = None
            final_pdf: Path | None = None
            if args.pdf:
                pdf_canvas = meta.get("canvas") if isinstance(meta.get("canvas"), (list, tuple)) and len(meta.get("canvas")) == 2 else (1920, 1080)
                if isinstance(ratio, str) and "x" in ratio:
                    try:
                        rw, rh = ratio.lower().split("x", 1)
                        pdf_canvas = (int(rw), int(rh))
                    except ValueError:
                        pass
                pdf_name = (Path(_normalize_out_name(args.out_name)).with_suffix(".pdf").name if args.out_name else "deck.pdf")
                staged_pdf = tmp / pdf_name
                export_html_to_pdf(offline, staged_pdf, width=int(pdf_canvas[0]), height=int(pdf_canvas[1]))
                final_pdf = dist / pdf_name
                replacements.append((staged_pdf, final_pdf))
            stage_review(tmp, replacements, html_committed=True, pptx_committed=receipt is not None,
                         exported_pptx_name=out_name if receipt is not None else None,
                         pptx_sha256=out_sha, pptx_origin=output if receipt is not None else None)
            _atomic_commit_files(dist, replacements, removals)
            if final_pdf is not None and final_pdf.is_file():
                print(f"pdf: {final_pdf}")
            if args.action == "first-draft" and args.visual_audit and final_pptx is not None and final_pptx.is_file():
                _ensure_scripts_path()
                from aesthetic_audit import audit_render_dir
                from com_renderer import render_pptx_via_com

                va_dir = dist / "visual-audit"
                com_res = render_pptx_via_com(final_pptx, va_dir, backend="auto")
                va_payload: dict = {"com_render": com_res}
                if com_res.get("ok"):
                    va_payload["aesthetic_audit"] = audit_render_dir(
                        va_dir,
                        write_overviews=True,
                        report_path=final_pptx.with_suffix(".first-draft.json"),
                        pptx_path=final_pptx,
                    )
                    va_payload["aesthetic_audit"].pop("pages", None)
                (va_dir / "visual-audit.json").write_text(
                    json.dumps(va_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
                )
                print(f"visual_audit: {va_dir / 'visual-audit.json'}")
            brand_audit_json_p: Path | None = None
            if args.action == "first-draft" and args.brand_spec is not None and final_pptx is not None and final_pptx.is_file():
                _ensure_scripts_path()
                from brand_audit import _atomic_write_json, audit_pptx_brand

                ba_rep = audit_pptx_brand(final_pptx, args.brand_spec)
                brand_audit_json_p = dist / "brand-audit.json"
                _atomic_write_json(brand_audit_json_p, ba_rep)
                print(
                    f"brand_audit: score={ba_rep['score']} passed={ba_rep['passed']} "
                    f"errors={ba_rep['error_count']} warnings={ba_rep['warning_count']} ({brand_audit_json_p})"
                )
            if args.action == "first-draft" and args.auto_repair and final_pptx is not None and final_pptx.is_file():
                _ensure_scripts_path()
                from auto_repair import repair_deck

                va_json_p = (dist / "visual-audit" / "visual-audit.json") if args.visual_audit else None
                rep = repair_deck(
                    deck,
                    report_path=final_pptx.with_suffix(".first-draft.json"),
                    visual_audit_path=va_json_p if (va_json_p and va_json_p.is_file()) else None,
                    brand_audit_path=brand_audit_json_p if (brand_audit_json_p and brand_audit_json_p.is_file()) else None,
                    brand_spec_path=args.brand_spec,
                    dry_run=False,
                    allow_layout_tune=args.allow_layout_tune,
                )
                if rep.get("repaired_slides"):
                    print(
                        f"auto_repair: 已自动微修 {rep['applied_count']} 处"
                        f"（目标页 {rep['only_slides_arg']}），执行单轮增量重编..."
                    )
                    rerun_argv = [
                        "first-draft",
                        str(deck),
                        "--only-slides",
                        rep["only_slides_arg"],
                    ]
                    if args.out_name:
                        rerun_argv.extend(["--out-name", args.out_name])
                    if args.pdf:
                        rerun_argv.append("--pdf")
                    if args.visual_audit:
                        rerun_argv.append("--visual-audit")
                    if args.brand_spec is not None:
                        rerun_argv.extend(["--brand-spec", str(args.brand_spec)])
                    if args.no_strict_aesthetic:
                        rerun_argv.append("--no-strict-aesthetic")
                    if args.template is not None:
                        rerun_argv.extend(["--template", str(args.template)])
                    if args.template_layout:
                        rerun_argv.extend(["--template-layout", args.template_layout])
                    main(rerun_argv)
                    return
    else:
        work_root = deck / "dist" if (deck / "dist").is_dir() else deck
        with export_stage(work_root) as stage:
            replacements = []
            stage_review(stage, replacements)
            _atomic_commit_files(work_root, replacements, [])
    print(deck / "review.html")


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, KeyError, RuntimeError, ImportError) as exc:
        sys.exit(f"yf-PPT：{exc}")
