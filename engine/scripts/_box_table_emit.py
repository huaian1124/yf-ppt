"""DOM 盒模型边框与原生可编辑 PowerPoint 表格发射器（由 html_to_pptx 拆出）。"""
from __future__ import annotations

from typing import Any

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from _font_map import PT_PER_PX, _set_run_fonts, _set_run_letter_spacing_px, map_fonts
from _media_emit import (
    _add_styled_line,
    _attach_alpha,
    _clear_shape_shadow,
    add_native_shape,
    parse_css_color,
    px_emu,
)


def px_pt(px: float) -> float:
    return max(4.0, px * 0.5)


def _emit_box_item(slide: Any, item: dict[str, Any]) -> None:
    r = item["rect"]
    x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
    if w <= 0.2 or h <= 0.2:
        return

    eff_op = float(item.get("opacity", 1.0))
    radius_px = float(item.get("radiusPx", 0.0))
    shape_kind = str(item.get("shape") or "").strip().lower() or None

    fill_rgba = None
    bg_parsed = parse_css_color(item.get("backgroundColor"))
    if bg_parsed:
        bg_alpha = bg_parsed[1] * eff_op
        if bg_alpha > 0.01:
            fill_rgba = (bg_parsed[0], bg_alpha)

    borders = item.get("borders") or {}
    border_styles = item.get("borderStyles") or {}
    parsed_edges: dict[str, tuple[float, RGBColor, float, str]] = {}
    for side in ("top", "right", "bottom", "left"):
        bw, bcol = borders.get(side, [0, ""])
        bstyle = str(border_styles.get(side) or "solid").lower()
        bw_f = float(bw or 0.0)
        if bw_f > 0.1:
            bp = parse_css_color(bcol)
            if bp and bp[1] * eff_op > 0.01:
                parsed_edges[side] = (bw_f, bp[0], bp[1] * eff_op, bstyle)

    # Check if all 4 edges are uniform
    uniform_border = False
    if len(parsed_edges) == 4:
        vals = list(parsed_edges.values())
        w0, c0, a0, s0 = vals[0]
        if all(abs(vw - w0) < 0.2 and vc == c0 and abs(va - a0) < 0.02 and vs == s0 for vw, vc, va, vs in vals[1:]):
            uniform_border = True

    if uniform_border:
        w0, c0, a0, s0 = parsed_edges["top"]
        add_native_shape(
            slide,
            x,
            y,
            w,
            h,
            fill_rgba=fill_rgba,
            border_rgba=(c0, a0),
            border_width_px=w0,
            radius_px=radius_px,
            border_style=s0,
            shape_kind=shape_kind,
        )
        return

    # Common 3+1 accent-edge card optimization: 3 identical edges + 1 solid accent edge -> 2 shapes instead of 5
    if len(parsed_edges) == 4:
        sides = ("top", "right", "bottom", "left")
        def _same_edge(a: tuple, b: tuple) -> bool:
            return abs(a[0] - b[0]) < 0.2 and a[1] == b[1] and abs(a[2] - b[2]) < 0.02 and a[3] == b[3]
        for accent_side in sides:
            others = [s for s in sides if s != accent_side]
            base = parsed_edges[others[0]]
            if all(_same_edge(parsed_edges[s], base) for s in others[1:]):
                bw_a, rgb_a, alpha_a, style_a = parsed_edges[accent_side]
                if style_a not in ("dashed", "dotted") and bw_a >= base[0]:
                    add_native_shape(
                        slide, x, y, w, h,
                        fill_rgba=fill_rgba,
                        border_rgba=(base[1], base[2]),
                        border_width_px=base[0],
                        radius_px=radius_px,
                        border_style=base[3],
                        shape_kind=shape_kind,
                    )
                    r_inset_y = min(radius_px * 0.75, h * 0.18) if radius_px > 1.0 else 0.0
                    r_inset_x = min(radius_px * 0.75, w * 0.18) if radius_px > 1.0 else 0.0
                    bar_rad = min(bw_a * 0.5, 4.0) if radius_px > 1.0 else 0.0
                    if accent_side == "top":
                        add_native_shape(slide, x + r_inset_x, y, max(2.0, w - 2.0 * r_inset_x), bw_a, fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "bottom":
                        add_native_shape(slide, x + r_inset_x, y + h - bw_a, max(2.0, w - 2.0 * r_inset_x), bw_a, fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "left":
                        add_native_shape(slide, x, y + r_inset_y, bw_a, max(2.0, h - 2.0 * r_inset_y), fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    elif accent_side == "right":
                        add_native_shape(slide, x + w - bw_a, y + r_inset_y, bw_a, max(2.0, h - 2.0 * r_inset_y), fill_rgba=(rgb_a, alpha_a), radius_px=bar_rad)
                    return

    # Otherwise emit fill shape first (if any), then crisp individual edge bars or dashed lines
    if fill_rgba:
        add_native_shape(
            slide,
            x,
            y,
            w,
            h,
            fill_rgba=fill_rgba,
            border_rgba=None,
            border_width_px=0.0,
            radius_px=radius_px,
            shape_kind=shape_kind,
        )

    for side, (bw_f, b_rgb, b_alpha, b_style) in parsed_edges.items():
        if b_style in ("dashed", "dotted"):
            if side == "top":
                _add_styled_line(slide, x, y + bw_f / 2.0, x + w, y + bw_f / 2.0, b_rgb, b_alpha, bw_f, b_style)
            elif side == "bottom":
                _add_styled_line(slide, x, y + h - bw_f / 2.0, x + w, y + h - bw_f / 2.0, b_rgb, b_alpha, bw_f, b_style)
            elif side == "left":
                _add_styled_line(slide, x + bw_f / 2.0, y, x + bw_f / 2.0, y + h, b_rgb, b_alpha, bw_f, b_style)
            elif side == "right":
                _add_styled_line(slide, x + w - bw_f / 2.0, y, x + w - bw_f / 2.0, y + h, b_rgb, b_alpha, bw_f, b_style)
            continue
        if side == "top":
            add_native_shape(slide, x, y, w, bw_f, fill_rgba=(b_rgb, b_alpha))
        elif side == "bottom":
            add_native_shape(slide, x, y + h - bw_f, w, bw_f, fill_rgba=(b_rgb, b_alpha))
        elif side == "left":
            add_native_shape(slide, x, y, bw_f, h, fill_rgba=(b_rgb, b_alpha))
        elif side == "right":
            add_native_shape(slide, x + w - bw_f, y, bw_f, h, fill_rgba=(b_rgb, b_alpha))


def _set_cell_border_xml(
    tc_pr: Any,
    tag_name: str,
    width_px: float,
    color_css: str,
    style: str,
    eff_op: float,
) -> None:
    for old in tc_pr.findall(qn(tag_name)):
        tc_pr.remove(old)
    ln = etree.SubElement(tc_pr, qn(tag_name))
    parsed = parse_css_color(color_css) if width_px > 0.1 else None
    if parsed and parsed[1] * eff_op > 0.01:
        rgb, alpha = parsed[0], parsed[1] * eff_op
        ln.set("w", str(max(6350, round(width_px * PT_PER_PX * 12700))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        srgb = etree.SubElement(sf, qn("a:srgbClr"))
        srgb.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")
        if alpha < 0.995:
            a_el = etree.SubElement(srgb, qn("a:alpha"))
            a_el.set("val", str(max(1000, min(100000, round(alpha * 100000)))))
        prst = etree.SubElement(ln, qn("a:prstDash"))
        if style == "dashed":
            prst.set("val", "dash")
        elif style == "dotted":
            prst.set("val", "sysDot")
        else:
            prst.set("val", "solid")
    else:
        etree.SubElement(ln, qn("a:noFill"))


def _emit_table_item(slide: Any, item: dict[str, Any], *, font_profile: str = "auto") -> Any:
    """Emit a native PowerPoint table object (<a:tbl>) preserving cell geometry, typography, fill & hairlines."""
    r = item["rect"]
    x, y, w, h = float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"])
    n_rows = int(item.get("nRows") or 0)
    n_cols = int(item.get("nCols") or 0)
    rows_data = item.get("rows") or []
    if n_rows < 2 or n_cols < 2 or not rows_data or w <= 2 or h <= 2:
        return None

    tbl_shape = slide.shapes.add_table(
        n_rows,
        n_cols,
        px_emu(x),
        px_emu(y),
        max(1, px_emu(w)),
        max(1, px_emu(h)),
    )
    tbl = tbl_shape.table

    # Disable default PowerPoint blue banding & theme table style so HTML fills/borders control appearance
    tbl_pr = tbl._tbl.find(qn("a:tblPr"))
    if tbl_pr is not None:
        for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
            tbl_pr.set(attr, "0")
        for sid in tbl_pr.findall(qn("a:tableStyleId")):
            tbl_pr.remove(sid)

    # Measure column widths from the first unmerged full-width row (fallback to even distribution)
    col_widths_px: list[float] = [w / n_cols] * n_cols
    for row_obj in rows_data:
        cells = row_obj.get("cells") or []
        if len(cells) == n_cols and all(int(c.get("colSpan", 1)) == 1 for c in cells):
            measured = [max(8.0, float((c.get("rect") or {}).get("w") or (w / n_cols))) for c in cells]
            tot = sum(measured) or w
            col_widths_px = [mw * (w / tot) for mw in measured]
            break

    for c_idx, cw in enumerate(col_widths_px):
        tbl.columns[c_idx].width = max(1, px_emu(cw))

    occupied: set[tuple[int, int]] = set()
    for r_idx, row_obj in enumerate(rows_data[:n_rows]):
        row_h = max(10.0, float(row_obj.get("heightPx") or (h / n_rows)))
        tbl.rows[r_idx].height = max(1, px_emu(row_h))
        c_cursor = 0
        for cell_data in row_obj.get("cells") or []:
            while (r_idx, c_cursor) in occupied and c_cursor < n_cols:
                c_cursor += 1
            if c_cursor >= n_cols:
                break
            c_span = max(1, min(int(cell_data.get("colSpan", 1)), n_cols - c_cursor))
            r_span = max(1, min(int(cell_data.get("rowSpan", 1)), n_rows - r_idx))
            for dr in range(r_span):
                for dc in range(c_span):
                    occupied.add((r_idx + dr, c_cursor + dc))

            cell = tbl.cell(r_idx, c_cursor)
            if c_span > 1 or r_span > 1:
                try:
                    cell.merge(tbl.cell(r_idx + r_span - 1, c_cursor + c_span - 1))
                except Exception:
                    pass

            eff_op = float(cell_data.get("opacity", 1.0))

            # Margins & vertical alignment
            cell.margin_top = px_emu(max(0.0, float(cell_data.get("padTop", 4.0)) * 0.6))
            cell.margin_bottom = px_emu(max(0.0, float(cell_data.get("padBottom", 4.0)) * 0.6))
            cell.margin_left = px_emu(max(0.0, float(cell_data.get("padLeft", 6.0)) * 0.7))
            cell.margin_right = px_emu(max(0.0, float(cell_data.get("padRight", 6.0)) * 0.7))
            va = str(cell_data.get("verticalAlign") or "middle")
            if va == "top":
                cell.vertical_anchor = MSO_ANCHOR.TOP
            elif va == "bottom":
                cell.vertical_anchor = MSO_ANCHOR.BOTTOM
            else:
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE

            # Per-side cell borders (explicit noFill on borderless sides)
            tc_pr = cell._tc.get_or_add_tcPr()
            cb = cell_data.get("borders") or {}
            for side_key, xml_tag in (("left", "a:lnL"), ("right", "a:lnR"), ("top", "a:lnT"), ("bottom", "a:lnB")):
                side_val = cb.get(side_key) or [0, "", "none"]
                bw_f = float(side_val[0] or 0.0)
                bcol = str(side_val[1] or "")
                bsty = str(side_val[2] or "solid").lower()
                _set_cell_border_xml(tc_pr, xml_tag, bw_f, bcol, bsty, eff_op)

            # DrawingML 要求单元格填充在边框元素之后。
            bg_alpha = float(cell_data.get("bgAlpha", 0.0))
            bg_parsed = parse_css_color(cell_data.get("backgroundColor"))
            if bg_parsed and bg_alpha > 0.01:
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg_parsed[0]
                _attach_alpha(cell.fill._xPr, bg_alpha)
            else:
                cell.fill.background()

            # Cell text & run styling
            tf = cell.text_frame
            tf.word_wrap = True
            text_val = str(cell_data.get("text") or "")
            align_str = str(cell_data.get("textAlign") or "left")
            p_align = PP_ALIGN.RIGHT if align_str == "right" else (PP_ALIGN.CENTER if align_str == "center" else PP_ALIGN.LEFT)
            font_size = float(cell_data.get("fontSize") or 18.0)
            font_weight = int(cell_data.get("fontWeight") or (600 if cell_data.get("isHeader") else 400))
            latin_tf, ea_tf, is_bold = map_fonts(
                str(cell_data.get("fontFamily") or ""),
                font_weight,
                font_profile=font_profile,
            )
            color_parsed = parse_css_color(cell_data.get("color"))
            ls_px = float(cell_data.get("letterSpacingPx") or 0.0)

            lines = text_val.splitlines() or [""]
            for l_idx, line_txt in enumerate(lines):
                p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                p.alignment = p_align
                p.space_before = Pt(0)
                p.space_after = Pt(0)
                run = p.add_run()
                run.text = line_txt
                run.font.size = Pt(max(6.0, font_size * PT_PER_PX))
                run.font.bold = is_bold
                run.font.italic = str(cell_data.get("fontStyle") or "") in ("italic", "oblique")
                run.font.name = latin_tf
                _set_run_fonts(run, latin_tf, ea_tf, font_size_px=font_size)
                _set_run_letter_spacing_px(run, ls_px)
                if color_parsed:
                    run.font.color.rgb = color_parsed[0]
                    alpha_val = color_parsed[1] * eff_op
                    if alpha_val < 0.995:
                        r_pr = run._r.get_or_add_rPr()
                        sf = r_pr.find(qn("a:solidFill"))
                        if sf is not None:
                            _attach_alpha(sf, alpha_val)
            c_cursor += c_span

    return tbl_shape
