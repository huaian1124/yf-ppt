"""核对原生内容、主体联动和静态放映风险。帧率以实测为准。"""
from __future__ import annotations

import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
import sys
from xml.etree import ElementTree
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SCRIPT_DIR = Path(__file__).resolve().parent
ENGINE = SCRIPT_DIR.parent / "engine" / "scripts"
if str(ENGINE) not in sys.path:
    sys.path.append(str(ENGINE))
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
from morph_geometry import change, duration
from native_charts import audit_charts
from text_review import PERIOD, PUNCT, analyze_morph_pair_semantics, check_region, critical, detect_layout_overlaps, headline_rank, similar
from deck_rhythm import audit_deck_rhythm
from typography import audit_cjk_typography
from motion_kit.palette import AI_PURPLE_BLUE_HEXES, detect_tailwind_hexes, wcag_contrast, hex_to_oklch

from _motion_rules import NS, _anchor_metrics, _detect_transition, _motion_review, hidden, moves
from _craft_rules import (
    BLOCKING_AESTHETIC_FLAGS,
    CJK_LATIN_STICKY_RE,
    CLICHE_NAME_RE,
    CN_STEP_MAP,
    CN_STEP_RE,
    DECISION_ACTION_SIGNAL_RE,
    EFF_SIZE_TAG_RE,
    EMOJI_RE,
    EMPTY_ACTION_PLACEHOLDER_RE,
    FINALE_DESCR_RE,
    GENERIC_THANK_YOU_RE,
    NON_BUSINESS_EXEMPT_RE,
    PAGE_NUM_STRIP_RE,
    SRC_SIZE_TAG_RE,
    STANDALONE_SEMVER_RE,
    STRICT_BUSINESS_RE,
    TOOL_LEAK_RE,
    _CJK_FONT_HINT_RE,
    _MONO_OR_MATH_FONT_RE,
    _cluster_circular_hues,
    _detect_nested_or_many_cards,
    _foreground_union_ratio,
    _has_three_equal_cards,
    _ink_on,
    _normalize_font_family,
    _slide_polarity,
    collect_craft_advisories,
)

MEDIA_TYPES = {"audio", "video", "media"}
MEDIA_NODES = MEDIA_TYPES | {"audioFile", "videoFile", "snd"}

_OMATH_TAG = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"


def editable_items(shapes, *, leaves=None):
    if leaves is None:
        leaves = _iter_leaf_shapes_with_bounds(shapes)
    for shape, *_ in leaves:
        if (
            shape.has_chart
            or shape.has_table
            or (shape.has_text_frame and shape.text.strip())
            or (shape.has_text_frame and shape._element.find(f".//{_OMATH_TAG}") is not None)
        ):
            yield shape


def _iter_leaf_shapes_with_bounds(
    shapes,
    offset_x: float = 0.0,
    offset_y: float = 0.0,
    scale_x: float = 1.0,
    scale_y: float = 1.0,
):
    """递归遍历所有可见叶子形状，并将组合（GROUP）内子坐标精确映射到幻灯片绝对坐标系。"""
    for shape in shapes:
        if hidden(shape):
            continue
        abs_l = offset_x + float(shape.left or 0) * scale_x
        abs_t = offset_y + float(shape.top or 0) * scale_y
        abs_w = float(shape.width or 0) * scale_x
        abs_h = float(shape.height or 0) * scale_y
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            xfrm = shape._element.find("p:grpSpPr/a:xfrm", NS)
            ch_off = xfrm.find("a:chOff", NS) if xfrm is not None else None
            ch_ext = xfrm.find("a:chExt", NS) if xfrm is not None else None
            cx = float(ch_off.get("x", "0")) if ch_off is not None else 0.0
            cy = float(ch_off.get("y", "0")) if ch_off is not None else 0.0
            cw = float(ch_ext.get("cx", "0")) if ch_ext is not None else 0.0
            ch = float(ch_ext.get("cy", "0")) if ch_ext is not None else 0.0
            if cw > 0 and ch > 0:
                nsx = abs_w / cw
                nsy = abs_h / ch
                nox = abs_l - cx * nsx
                noy = abs_t - cy * nsy
            else:
                nsx, nsy, nox, noy = scale_x, scale_y, abs_l, abs_t
            yield from _iter_leaf_shapes_with_bounds(shape.shapes, nox, noy, nsx, nsy)
        else:
            yield shape, abs_l, abs_t, abs_w, abs_h


def _visible_canvas_ratio(left: float, top: float, width: float, height: float, slide_w: float, slide_h: float) -> float:
    """计算形状与幻灯片画布实际交集的可见覆盖面积比例（过滤画外待入场对象）。"""
    ix1 = max(0.0, left)
    iy1 = max(0.0, top)
    ix2 = min(slide_w, left + width)
    iy2 = min(slide_h, top + height)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    return ((ix2 - ix1) * (iy2 - iy1)) / max(1.0, slide_w * slide_h)


def _picture_raw_source_size(shape, embedded_w: int, embedded_h: int) -> tuple[int, int]:
    """解析图片源尺寸（优先读取 yf-eff-size / yf-src-size，否则回退内嵌像素尺寸）。"""
    c_nv_pr = shape._element.find("./p:nvPicPr/p:cNvPr", NS)
    if c_nv_pr is not None:
        descr = c_nv_pr.get("descr") or ""
        m_eff = EFF_SIZE_TAG_RE.search(descr)
        if m_eff:
            return int(m_eff.group(1)), int(m_eff.group(2))
        m_src = SRC_SIZE_TAG_RE.search(descr)
        if m_src:
            return int(m_src.group(1)), int(m_src.group(2))
    return embedded_w, embedded_h


def _shape_finale_meta(shape) -> tuple[str, str, str | None] | None:
    """提取前缀无关的尾页语义角色（优先读 ECMA-376 cNvPr/@descr，兼容旧版默认 !!decision-/!!defense- 前缀）。"""
    c_nv_pr = shape._element.find("./p:nvSpPr/p:cNvPr", NS)
    if c_nv_pr is not None:
        m = FINALE_DESCR_RE.search(c_nv_pr.get("descr") or "")
        if m:
            return m.group(1), m.group(2), m.group(3)
    name = shape.name or ""
    if name.startswith("!!decision-"):
        rest = name[len("!!decision-"):]
        if rest == "panel-empty":
            return "decision", "panel-empty", None
        for role in ("act", "meta", "tag"):
            if rest.startswith(f"{role}-"):
                return "decision", role, rest[len(role) + 1:]
        return "decision", rest, None
    if name.startswith("!!defense-"):
        rest = name[len("!!defense-"):]
        if rest == "anchors-empty":
            return "defense", "anchors-empty", None
        for role in ("val", "lbl"):
            if rest.startswith(f"{role}-"):
                return "defense", role, rest[len(role) + 1:]
        return "defense", rest, None
    return None


def _effective_run_font_pt(run, para, container, slide) -> float | None:
    """解析文字段实际生效字号（兼容普通文本框与表格单元格）：run -> paragraph defRPr -> textFrame lstStyle -> master bodyStyle。"""
    if run.font.size is not None:
        return round(run.font.size.pt, 1)
    if para.font.size is not None:
        return round(para.font.size.pt, 1)
    p_pr = para._p.find("a:pPr", NS)
    if p_pr is not None:
        def_rpr = p_pr.find("a:defRPr", NS)
        if def_rpr is not None and def_rpr.get("sz"):
            try:
                return round(int(def_rpr.get("sz")) / 100.0, 1)
            except ValueError:
                pass
    lvl = max(0, min(8, int(getattr(para, "level", 0) or 0)))
    lvl_tag = f"a:lvl{lvl + 1}pPr"
    tf = getattr(container, "text_frame", None)
    tx_body = getattr(tf, "_txBody", None) if tf is not None else None
    if tx_body is not None:
        el = tx_body.find(f"a:lstStyle/{lvl_tag}/a:defRPr", NS)
        if el is not None and el.get("sz"):
            try:
                return round(int(el.get("sz")) / 100.0, 1)
            except ValueError:
                pass
    try:
        master = slide.slide_layout.slide_master._element
        el = master.find(f"p:txStyles/p:bodyStyle/{lvl_tag}/a:defRPr", NS)
        if el is not None and el.get("sz"):
            return round(int(el.get("sz")) / 100.0, 1)
    except Exception:
        pass
    return None


def audit(
    path: Path,
    *,
    strict_aesthetic: bool = False,
    delivery_mode: str = "auto",
    previous_snapshot: dict | None = None,
):
    deck = Presentation(path)
    mode = str(delivery_mode or "auto").strip().lower()
    if mode not in ("auto", "motion", "static", "template"):
        raise ValueError(f"不支持的 delivery_mode：{delivery_mode}（可用：auto|motion|static|template）")
    allow_static = mode in ("static", "template")
    errors, warnings, pages = [], [], []
    anti_ai_flags: set[str] = set()

    def flag(code, message):
        anti_ai_flags.add(code)
        target = errors if strict_aesthetic and code in BLOCKING_AESTHETIC_FLAGS else warnings
        target.append(message)

    previous = None
    pair_report = []
    background_risks: list[dict] = []
    chart_report = audit_charts(deck, errors, warnings, previous_snapshot=previous_snapshot)
    media = []
    media_files = 0
    with ZipFile(path) as package:
        for name in package.namelist():
            if name.startswith("ppt/media/"):
                media_files += 1
            if name.startswith("ppt/slides/_rels/") and name.endswith(".rels"):
                relationships = ElementTree.fromstring(package.read(name))
                media.extend(rel.get("Target", "未知目标") for rel in relationships
                             if rel.get("Type", "").rsplit("/", 1)[-1] in MEDIA_TYPES)

    if media:
        errors.append("普通首稿中的媒体播放关系须清理：" + "、".join(dict.fromkeys(media)))

    visible_list = [s for s in deck.slides if s._element.get("show") not in ("0", "false")]
    total_visible = len(visible_list)
    _visible_trans = [_detect_transition(s._element) for s in visible_list[1:]]
    _deck_has_morph = any(t in ("morph", "morph-char", "morph-word") for t in _visible_trans)
    _deck_fade_count = sum(1 for t in _visible_trans if t == "fade")
    transition_kinds: set[str] = set()
    organic_primitives: set[str] = set()
    hero_morph_count = 0
    morph_pairs = 0
    rotated_morph_pairs = 0
    rhythm_pairs = 0
    timing_pages = 0
    all_srgb_hexes: set[str] = set()
    three_card_pages: list[int] = []
    polarity_seq: list[tuple[int, str]] = []
    small_body_pages: list[str] = []
    tool_leak_hits: list[str] = []
    standalone_version_hits: list[str] = []
    cliche_name_hits: list[str] = []
    wall_text_pages: list[str] = []
    emoji_pages: list[str] = []
    total_emojis = 0
    low_res_fullbleed_pages: list[str] = []
    below_2k_fullbleed_pages: list[str] = []
    raster_images_checked = 0
    fullbleed_images_checked = 0
    min_source_w: int | None = None
    min_embedded_w: int | None = None
    min_fullbleed_w: int | None = None
    low_contrast_native: list[str] = []
    cjk_latin_sticky_hits = 0
    short_notes_pages: list[int] = []
    floating_num_positions: dict[str, list[tuple[int, float, float]]] = {}
    blinds_pages: list[int] = []
    fan_pages: list[int] = []
    slide_text_records: list[dict] = []
    slide_typo_inputs: list[dict] = []
    slide_rhythm_inputs: list[dict] = []
    text_layouts = []
    layout_overlaps: list[dict] = []
    craft_advisories: list[dict] = []
    flat_hierarchy_pages: list[str] = []
    nested_card_pages: list[str] = []
    cramped_pages: list[str] = []
    cjk_families: dict[str, str] = {}
    latin_families: dict[str, str] = {}
    accent_fill_hues: list[float] = []
    next_trans_after_first = _detect_transition(visible_list[1]._element) if total_visible >= 2 else "none"

    for page, slide in enumerate(deck.slides, 1):
        if slide._element.get("show") in ("0", "false"):
            continue
        if any(node.tag.rsplit("}", 1)[-1] in MEDIA_NODES
               for node in slide._element.iter() if isinstance(node.tag, str)):
            errors.append(f"第 {page} 页存在音视频播放对象。")
        for clr_el in slide._element.iter(f"{{{NS['a']}}}srgbClr"):
            v = (clr_el.get("val") or "").strip().upper()
            if len(v) == 6 and v not in ("000000", "FFFFFF"):
                all_srgb_hexes.add(v)
        polarity_seq.append((page, _slide_polarity(slide, deck.slide_width, deck.slide_height)))
        if _has_three_equal_cards(slide, deck.slide_width, deck.slide_height):
            three_card_pages.append(page)
        leaf_shapes = list(_iter_leaf_shapes_with_bounds(slide.shapes))
        native = list(editable_items(slide.shapes, leaves=leaf_shapes))
        timed = slide._element.find("p:timing", NS) is not None
        page_overlaps = detect_layout_overlaps(
            leaf_shapes, deck.slide_width, deck.slide_height, page=page, timed=timed
        )
        if page_overlaps:
            layout_overlaps.extend(page_overlaps)
        current = {}
        use_bg_overflow = False
        small_pics = 0
        slide_texts: list[str] = []
        text_origins = []
        priority = (-1, 0, 0)
        pending, region_issues = set(), []
        title_ph = any(s._element.xpath("./p:nvSpPr/p:nvPr/p:ph[@type='title' or @type='ctrTitle']") for s in native)
        headline = ""
        headline_pt = 0
        body_pts: list[float] = []
        max_title_pt = 0.0
        dec_nums_on_page: set[int] = set()
        has_content_visual = False
        page_emojis = 0
        page_body_chars = 0
        page_max_box_chars = 0
        page_body_run_pts: list[float] = []
        page_all_content_pts: set[float] = set()
        page_fg_boxes: list[tuple[float, float, float, float]] = []
        page_has_table = False
        # 采集幻灯片纯底色与是否含全幅照片（仅在明确纯色背景上执行静态 WCAG 实测，避免照片/渐变误报）
        bg = slide._element.find("p:cSld/p:bg", NS)
        bg_el = bg.find("p:bgPr/a:solidFill/a:srgbClr", NS) if bg is not None else None
        slide_solid_bg = bg_el.get("val") if bg_el is not None and not len(bg_el) else None
        complex_bg = bg is not None and not slide_solid_bg and bg.find("p:bgPr/a:noFill", NS) is None
        has_large_bg_pic = any(
            sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            and _visible_canvas_ratio(al, at, aw, ah, float(deck.slide_width), float(deck.slide_height)) >= 0.45
            for sh, al, at, aw, ah in leaf_shapes
        )
        table_small_hits: list[str] = []
        dec_acts: dict[str, str] = {}
        dec_metas: dict[str, str] = {}
        dec_tags: dict[str, str] = {}
        has_decision_prim = False
        has_decision_empty = False
        def_vals: dict[str, str] = {}
        def_lbls: dict[str, str] = {}
        has_defense_prim = False
        has_defense_empty = False

        # 1. 递归审计所有可见叶子形状（含组合 GROUP 内文本、原生表格单元格与全部可见动效位图）
        for leaf_idx, (shape, abs_l, abs_t, abs_w, abs_h) in enumerate(leaf_shapes):
            fmeta = _shape_finale_meta(shape)
            if fmeta is not None:
                fkind, frole, fidx = fmeta
                sh_txt = shape.text.strip() if shape.has_text_frame else ""
                if fkind == "decision":
                    has_decision_prim = True
                    if frole == "panel-empty":
                        has_decision_empty = True
                    elif frole == "act" and fidx is not None:
                        dec_acts[fidx] = sh_txt
                    elif frole == "meta" and fidx is not None:
                        dec_metas[fidx] = sh_txt
                    elif frole == "tag" and fidx is not None:
                        dec_tags[fidx] = sh_txt
                elif fkind == "defense":
                    has_defense_prim = True
                    if frole == "anchors-empty":
                        has_defense_empty = True
                    elif frole == "val" and fidx is not None:
                        def_vals[fidx] = sh_txt
                    elif frole == "lbl" and fidx is not None:
                        def_lbls[fidx] = sh_txt

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                vis_area = _visible_canvas_ratio(abs_l, abs_t, abs_w, abs_h, float(deck.slide_width), float(deck.slide_height))
                if vis_area > 0.001:
                    raster_images_checked += 1
                if vis_area < 0.015 and vis_area > 0.0 and not shape.name.startswith("!!"):
                    small_pics += 1
                elif 0.04 <= vis_area <= 0.85:
                    has_content_visual = True
                # 按画内可见覆盖面积检查全屏位图，并将 PowerPoint 内部四边裁切与画外放大比例折算为真实可见像素
                if vis_area >= 0.65 and not shape.name.startswith(("!!sunburst", "!!rotor-")):
                    try:
                        emb_w, emb_h = int(shape.image.size[0]), int(shape.image.size[1])
                        raw_src_w, raw_src_h = _picture_raw_source_size(shape, emb_w, emb_h)
                        target_aspect = float(deck.slide_width) / max(1.0, float(deck.slide_height))
                        cl = max(0.0, float(getattr(shape, "crop_left", 0.0) or 0.0))
                        cr = max(0.0, float(getattr(shape, "crop_right", 0.0) or 0.0))
                        ct = max(0.0, float(getattr(shape, "crop_top", 0.0) or 0.0))
                        cb = max(0.0, float(getattr(shape, "crop_bottom", 0.0) or 0.0))
                        keep_w_crop = max(0.01, 1.0 - cl - cr)
                        keep_h_crop = max(0.01, 1.0 - ct - cb)
                        ix1 = max(0.0, abs_l)
                        ix2 = min(float(deck.slide_width), abs_l + abs_w)
                        iy1 = max(0.0, abs_t)
                        iy2 = min(float(deck.slide_height), abs_t + abs_h)
                        keep_w_canvas = max(0.01, (ix2 - ix1) / max(1.0, abs_w))
                        keep_h_canvas = max(0.01, (iy2 - iy1) / max(1.0, abs_h))

                        vis_src_w = max(1, int(round(raw_src_w * keep_w_crop * keep_w_canvas)))
                        vis_src_h = max(1, int(round(raw_src_h * keep_h_crop * keep_h_canvas)))
                        vis_emb_w = max(1, int(round(emb_w * keep_w_crop * keep_w_canvas)))
                        vis_emb_h = max(1, int(round(emb_h * keep_h_crop * keep_h_canvas)))
                        src_w = max(1, min(vis_src_w, int(round(vis_src_h * target_aspect))))
                        eff_emb_w = max(1, min(vis_emb_w, int(round(vis_emb_h * target_aspect))))
                        eff_w = min(src_w, eff_emb_w)

                        fullbleed_images_checked += 1
                        min_source_w = src_w if min_source_w is None else min(min_source_w, src_w)
                        min_embedded_w = eff_emb_w if min_embedded_w is None else min(min_embedded_w, eff_emb_w)
                        min_fullbleed_w = eff_w if min_fullbleed_w is None else min(min_fullbleed_w, eff_w)
                        if eff_w < 1920:
                            tag = f"P{page}(源{src_w}px/嵌{eff_emb_w}px)" if src_w != eff_emb_w else f"P{page}({eff_w}px)"
                            low_res_fullbleed_pages.append(tag)
                        elif eff_w < 2560:
                            tag = f"P{page}(源{src_w}px/嵌{eff_emb_w}px)" if src_w != eff_emb_w else f"P{page}({eff_w}px)"
                            below_2k_fullbleed_pages.append(tag)
                    except Exception:
                        pass
            if shape.has_chart or shape.has_table:
                has_content_visual = True
                page_fg_boxes.append((abs_l, abs_t, abs_w, abs_h))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE and not shape.name.startswith("!!"):
                pic_vis = _visible_canvas_ratio(abs_l, abs_t, abs_w, abs_h, float(deck.slide_width), float(deck.slide_height))
                if 0.005 < pic_vis < 0.85:
                    page_fg_boxes.append((abs_l, abs_t, abs_w, abs_h))
            if (
                not shape.has_chart
                and not shape.has_table
                and shape.shape_type != MSO_SHAPE_TYPE.PICTURE
                and not shape.name.startswith("!!")
                and shape._element.tag.endswith("}sp")
            ):
                sp_pr = shape._element.find("p:spPr", NS)
                is_bg_rect = abs_w >= deck.slide_width * 0.92 and abs_h >= deck.slide_height * 0.92
                if sp_pr is not None and not is_bg_rect:
                    for fill_clr in (
                        *sp_pr.findall("a:solidFill/a:srgbClr", NS),
                        *sp_pr.findall("a:gradFill/a:gsLst/a:gs/a:srgbClr", NS),
                    ):
                        hx_val = (fill_clr.get("val") or "").strip().upper()
                        if len(hx_val) == 6:
                            _, c_val, h_val = hex_to_oklch(hx_val)
                            if c_val >= 0.08:
                                accent_fill_hues.append(h_val)
                    sh_vis = _visible_canvas_ratio(abs_l, abs_t, abs_w, abs_h, float(deck.slide_width), float(deck.slide_height))
                    if 0.005 < sh_vis < 0.85 and (
                        sp_pr.find("a:solidFill", NS) is not None
                        or sp_pr.find("a:gradFill", NS) is not None
                        or sp_pr.find("a:ln/a:solidFill", NS) is not None
                    ):
                        page_fg_boxes.append((abs_l, abs_t, abs_w, abs_h))
            if shape.has_table:
                page_has_table = True
                seen_tcs: set[int] = set()
                for r_idx, row in enumerate(shape.table.rows, start=1):
                    for c_idx, cell in enumerate(row.cells, start=1):
                        tc_id = id(cell._tc)
                        if tc_id in seen_tcs:
                            continue
                        seen_tcs.add(tc_id)
                        cell_txt = cell.text.strip()
                        if not cell_txt:
                            continue
                        slide_texts.append(cell_txt)
                        m_leak = TOOL_LEAK_RE.search(cell_txt)
                        if m_leak:
                            tool_leak_hits.append(f"P{page}表R{r_idx}C{c_idx}:{m_leak.group(0)}")
                        else:
                            m_ver = STANDALONE_SEMVER_RE.search(cell_txt)
                            if m_ver:
                                standalone_version_hits.append(f"P{page}表R{r_idx}C{c_idx}:{m_ver.group(0)}")
                        m_cliche = CLICHE_NAME_RE.search(cell_txt)
                        if m_cliche:
                            cliche_name_hits.append(f"P{page}表R{r_idx}C{c_idx}:{m_cliche.group(0)}")
                        em_cnt = len(EMOJI_RE.findall(cell_txt))
                        if em_cnt:
                            page_emojis += em_cnt
                            total_emojis += em_cnt
                        compact_cell = len(re.sub(r"\s+", "", cell_txt))
                        if not compact_cell:
                            continue
                        cell_small: list[float] = []
                        for p_obj in cell.text_frame.paragraphs:
                            for r_obj in p_obj.runs:
                                if not (r_obj.text or "").strip():
                                    continue
                                pt_val = _effective_run_font_pt(r_obj, p_obj, cell, slide)
                                if pt_val is not None and pt_val < 13.95:
                                    cell_small.append(pt_val)
                        if cell_small:
                            table_small_hits.append(f"P{page}表R{r_idx}C{c_idx}({min(cell_small):.1f}pt)")
            if shape.has_text_frame:
                txt_clean = shape.text.strip()
                if txt_clean:
                    slide_texts.append(txt_clean)
                    m_leak = TOOL_LEAK_RE.search(txt_clean)
                    if m_leak:
                        tool_leak_hits.append(f"P{page}:{m_leak.group(0)}")
                    else:
                        m_ver = STANDALONE_SEMVER_RE.search(txt_clean)
                        if m_ver:
                            standalone_version_hits.append(f"P{page}:{m_ver.group(0)}")
                    m_cliche = CLICHE_NAME_RE.search(txt_clean)
                    if m_cliche:
                        cliche_name_hits.append(f"P{page}:{m_cliche.group(0)}")
                    em_cnt = len(EMOJI_RE.findall(txt_clean))
                    if em_cnt:
                        page_emojis += em_cnt
                        total_emojis += em_cnt
                    # 豁免 URL 与代码路径后统计明显中英粘连
                    if "http://" not in txt_clean and "https://" not in txt_clean and "\\" not in txt_clean:
                        cjk_latin_sticky_hits += len(CJK_LATIN_STICKY_RE.findall(txt_clean))
                    is_footer_or_header = (abs_t >= deck.slide_height * 0.87 or abs_t <= deck.slide_height * 0.11)
                    compact_len = len(re.sub(r"\s+", "", txt_clean))
                    important = critical(txt_clean, is_footer_or_header)
                    if PUNCT.search(txt_clean):
                        pending.add(f"{shape.name} 检查中文标点或数字单位断行")
                    is_engine_motion_prim = shape.name.startswith((
                        "!!turn-", "!!acc-card-", "!!rail-", "!!stage-", "!!pframe-",
                        "!!petal-", "!!fan_", "!!curtain-", "!!capsule-", "!!wheel-",
                        "!!ring_", "!!rotor-", "!!orbit-", "!!ribbon-", "!!parallax-",
                    ))
                    if not is_footer_or_header and not is_engine_motion_prim:
                        page_body_chars += compact_len
                        page_max_box_chars = max(page_max_box_chars, compact_len)
                    is_pure_2d_num = bool(re.fullmatch(r"0?[1-9]", txt_clean))
                    is_page_num_only = not PAGE_NUM_STRIP_RE.sub("", txt_clean).strip()
                    visible_text = (not is_page_num_only and compact_len >= 3
                                    and _visible_canvas_ratio(abs_l, abs_t, abs_w, abs_h,
                                                              deck.slide_width, deck.slide_height) > 0)
                    eff_bg = check_region(
                        leaf_idx, leaf_shapes, deck.slide_width, deck.slide_height,
                        slide_solid_bg, timed, region_issues, pending,
                        page=page, risks=background_risks, complex_bg=complex_bg,
                    )
                    sh_fill_el = shape._element.find("./p:spPr/a:solidFill/a:srgbClr", NS)
                    is_short_badge = sh_fill_el is not None and compact_len <= 4
                    exempt_font_floor = is_page_num_only or (not important and (
                        is_footer_or_header or is_pure_2d_num or compact_len <= 2 or is_short_badge))
                    largest = 0.0
                    for p_obj in shape.text_frame.paragraphs:
                        for r_obj in p_obj.runs:
                            rtxt = (r_obj.text or "").strip()
                            if not rtxt:
                                continue
                            r_pr = r_obj._r.find("a:rPr", NS)
                            font_candidates: list[tuple[str | None, bool]] = [(r_obj.font.name, False)]
                            if r_pr is not None:
                                lat_el = r_pr.find("a:latin", NS)
                                ea_el = r_pr.find("a:ea", NS)
                                if lat_el is not None:
                                    font_candidates.append((lat_el.get("typeface"), False))
                                if ea_el is not None:
                                    font_candidates.append((ea_el.get("typeface"), True))
                            if not is_engine_motion_prim:
                                for raw_fname, is_ea in font_candidates:
                                    norm_fn = _normalize_font_family(raw_fname)
                                    if norm_fn and not _MONO_OR_MATH_FONT_RE.search(norm_fn):
                                        if is_ea or _CJK_FONT_HINT_RE.search(norm_fn):
                                            cjk_families.setdefault(norm_fn.casefold(), norm_fn)
                                        else:
                                            latin_families.setdefault(norm_fn.casefold(), norm_fn)
                            pt_val = _effective_run_font_pt(r_obj, p_obj, shape, slide)
                            if pt_val is None:
                                continue
                            if not is_footer_or_header and not is_page_num_only and not is_engine_motion_prim:
                                page_body_run_pts.append(pt_val)
                                page_all_content_pts.add(round(pt_val))
                            max_title_pt = max(max_title_pt, pt_val)
                            largest = max(largest, pt_val)
                            if is_page_num_only and pt_val < 10.95:
                                pending.add(f"{shape.name} 页码低于 11 磅")
                            if visible_text and abs_t < deck.slide_height * 0.55:
                                rank = headline_rank(shape, txt_clean, pt_val, abs_t / deck.slide_height)
                                if rank > priority:
                                    priority = rank
                                    headline, headline_pt = txt_clean, pt_val
                            if is_pure_2d_num and pt_val >= 36.0:
                                dec_nums_on_page.add(int(txt_clean))
                                if shape.name.startswith("!!"):
                                    floating_num_positions.setdefault(shape.name, []).append(
                                        (page, (abs_l + abs_w / 2) / max(1, deck.slide_width),
                                         (abs_t + abs_h / 2) / max(1, deck.slide_height))
                                    )
                            # 统一精确硬下限 14pt（解析继承字号且覆盖顶层与组合内短正文）
                            if (not exempt_font_floor) and pt_val < 13.95:
                                body_pts.append(pt_val)
                            fill = r_obj._r.find("./a:rPr/a:solidFill", NS)
                            if eff_bg and fill is not None:
                                fg_hex = _ink_on(fill, eff_bg, timed)
                                if not fg_hex:
                                    pending.add(f"{shape.name} 字色或透明度需看成图")
                                    continue
                                floor = 3.0 if (pt_val >= 18.0 or bool(r_obj.font.bold and pt_val >= 14.0)) else 4.5
                                ratio = wcag_contrast(fg_hex, eff_bg)
                                if ratio < floor:
                                    low_contrast_native.append(f"P{page} {shape.name}({ratio:.2f}:1<{floor:.1f}:1)")
                    if visible_text and not is_footer_or_header:
                        text_origins.append((abs_l/deck.slide_width, abs_t/deck.slide_height,
                                             abs_w/deck.slide_width, largest))
                        if not shape.name.startswith("!!"):
                            page_fg_boxes.append((abs_l, abs_t, abs_w, abs_h))
        if region_issues:
            (errors if strict_aesthetic else warnings).append(f"第 {page} 页 " + "、".join(region_issues[:5]))
        # 2. 顶层 Morph 锚点与 useBgFill 溢出核验
        for shape in slide.shapes:
            if shape._element.get("useBgFill") == "1":
                # 原生折扇 pie (!!fan_) 故意以画布角为满圆圆心，仅扇面落画内，旋转时背景锁死无裁切穿帮
                if not shape.name.startswith(("!!fan_", "!!wheel-")):
                    if (shape.left < -deck.slide_width * 0.08 or shape.top < -deck.slide_height * 0.08
                            or shape.left + shape.width > deck.slide_width * 1.08
                            or shape.top + shape.height > deck.slide_height * 1.08):
                        use_bg_overflow = True
            if not shape.name.startswith("!!"):
                continue
            for pfx, tag in (
                ("!!petal-", "petal_bloom"), ("!!fan_", "folding_fan"), ("!!curtain-", "cinema_curtain"),
                ("!!capsule-", "capsule_wave"), ("!!wheel-", "wheel_anchor"), ("!!ring_", "aperture_rings"),
                ("!!rotor-", "edge_rotor"), ("!!orbit-", "orbit_ring"), ("!!ribbon-", "ribbon_bar"),
                ("!!parallax-", "parallax_pair"), ("!!essay-", "visual_essay_finale"),
                ("!!defense-", "defense_finale"), ("!!decision-", "decision_finale"),
                ("!!rail-", "depth_rail"), ("!!stage-", "stage_anchor"),
                ("!!acc-card-", "accordion_deck"), ("!!pframe-", "parallax_frame"),
            ):
                if shape.name.startswith(pfx):
                    organic_primitives.add(tag)
            if "lens" in shape.name:
                organic_primitives.add("optical_lens")
            if "scrim" in shape.name:
                organic_primitives.add("gradient_scrim")
            if shape.name in current:
                errors.append(f"第 {page} 页的锚点名称重复：{shape.name}。")
            current[shape.name] = shape

        if body_pts:
            small_body_pages.append(f"P{page}({min(body_pts):.1f}pt)")
        if table_small_hits:
            small_body_pages.extend(table_small_hits)
        if page_emojis >= 3:
            emoji_pages.append(f"P{page}({page_emojis}枚)")
        if page_max_box_chars > 180 or page_body_chars > 450:
            wall_text_pages.append(f"P{page}({page_body_chars}字)")
        is_inner_page = (1 < page < total_visible)
        if (
            is_inner_page
            and page_body_chars >= 40
            and len(page_all_content_pts) >= 2
            and page_body_run_pts
            and not (page_has_table and len(text_origins) == 0)
        ):
            sorted_pts = sorted(page_body_run_pts)
            med_pt = sorted_pts[len(sorted_pts) // 2]
            hi_pt = sorted_pts[-1]
            if med_pt > 0 and (hi_pt / med_pt) < 1.45:
                flat_hierarchy_pages.append(f"P{page}({hi_pt:.0f}/{med_pt:.0f}pt)")
        has_nest_cards, card_box_cnt = _detect_nested_or_many_cards(
            leaf_shapes, float(deck.slide_width), float(deck.slide_height)
        )
        if has_nest_cards or card_box_cnt >= 6:
            nested_card_pages.append(f"P{page}({'嵌套容器' if has_nest_cards else f'{card_box_cnt}张卡片'})")
        fg_union = _foreground_union_ratio(page_fg_boxes, float(deck.slide_width), float(deck.slide_height))
        n_tb = len(text_origins)
        left_tb = sum(1 for xr, _, wr, _ in text_origins if (xr + wr / 2.0) < 0.5)
        half_packed = n_tb >= 4 and (max(left_tb, n_tb - left_tb) / n_tb) > 0.85 and page_body_chars > 220
        if fg_union > 0.78 or half_packed:
            cramped_pages.append(
                f"P{page}(占比{fg_union:.0%})" if fg_union > 0.78 else f"P{page}(半边堆砌{page_body_chars}字)"
            )
        # 装饰大数字与「第一步/第X章」双编号冲突检查，并逐行核验尾页原语实际非空文本内容（前缀无关）
        joined_txt = " ".join(slide_texts)
        dec_row_keys = dec_acts.keys() | dec_metas.keys() | dec_tags.keys()
        valid_decision_actions = sum(1 for k in dec_row_keys if dec_acts.get(k))
        incomplete_decision_row = any(not dec_acts.get(k) for k in dec_row_keys)
        def_keys = def_vals.keys() | def_lbls.keys()
        valid_defense_anchors = sum(1 for k in def_keys if def_vals.get(k) and def_lbls.get(k))
        incomplete_defense_anchor = any(not (def_vals.get(k) and def_lbls.get(k)) for k in def_keys)
        slide_text_records.append({
            "page": page,
            "text": joined_txt,
            "has_decision_prim": has_decision_prim,
            "has_decision_empty": has_decision_empty or bool(EMPTY_ACTION_PLACEHOLDER_RE.search(joined_txt)),
            "valid_decision_actions": valid_decision_actions,
            "incomplete_decision_row": incomplete_decision_row,
            "has_defense_prim": has_defense_prim,
            "has_defense_empty": has_defense_empty,
            "valid_defense_anchors": valid_defense_anchors,
            "incomplete_defense_anchor": incomplete_defense_anchor,
        })
        slide_typo_inputs.append({"page": page, "title": headline, "texts": list(slide_texts)})
        center_x = (
            round(sum(x + w / 2.0 for x, _, w, _ in text_origins) / len(text_origins), 3)
            if text_origins
            else 0.5
        )
        slide_rhythm_inputs.append({
            "page": page,
            "char_count": len(joined_txt),
            "text_box_count": len(text_origins),
            "object_count": len(native),
            "max_font_pt": max_title_pt,
            "has_chart": any(item.has_chart for item in native) or any(
                str(getattr(s, "name", "")).startswith("advchart-")
                for s, _, _, _, _ in leaf_shapes
            ),
            "has_table": any(item.has_table for item in native),
            "has_diagram": any(
                str(getattr(s, "name", "")).startswith(("!!diag-", "diag-"))
                or "diagram" in str(getattr(s, "name", "")).lower()
                for s, _, _, _, _ in leaf_shapes
            ),
            "has_media": bool(has_content_visual or has_large_bg_pic),
            "has_decision": has_decision_prim,
            "has_defense": has_defense_prim,
            "center_x_ratio": center_x,
        })
        if dec_nums_on_page:
            for m_step in CN_STEP_RE.finditer(joined_txt):
                raw_s = m_step.group(1)
                step_num = int(raw_s) if raw_s.isdigit() else CN_STEP_MAP.get(raw_s, 0)
                if step_num and step_num not in dec_nums_on_page:
                    anti_ai_flags.add("dual-numbering-conflict")
                    warnings.append(f"第 {page} 页大号装饰数字 {sorted(dec_nums_on_page)} 与「{m_step.group(0)}」不一致，易造成编号混乱。")
                    break
        # 占位讲者备注检查
        if slide.has_notes_slide:
            nt = (slide.notes_slide.notes_text_frame.text or "").strip()
            if 1 <= len(nt) < 15:
                short_notes_pages.append(page)
        if headline.startswith(("“", "「")) and headline in slide_texts:
            idx = slide_texts.index(headline)
            if idx+1 < len(slide_texts) and slide_texts[idx+1].endswith(("”", "」")):
                headline += slide_texts[idx+1]
        if headline and headline in slide_texts:
            earlier = [s.text.strip() for s, _, top, _, _ in leaf_shapes if s.has_text_frame
                       and top >= deck.slide_height * .87]
            if any(t in earlier for t in slide_texts[:slide_texts.index(headline)]):
                pending.add("底栏排在标题之前，请核对阅读顺序")
        # 仅标记可定位的套话，不以缺少数字否定引语或定性观察。
        if headline_pt >= 22 and not re.search(r'[“”「」《》"]|(?:回归分析|研究方法|实证研究|文献综述)$', headline):
            phrases = set(re.findall(r"赋能|聚力|共创|引领|重塑|驱动|全面升级|新篇章|新未来|新高度|新生态|新动能|新征程|新格局", headline))
            if len(phrases) >= 2:
                anti_ai_flags.add("abstract-no-evidence")
                warnings.append(f"第 {page} 页大字「{headline[:36]}」含多处泛化表达，核对主语、变化和依据。原话或品牌口号可保留。")
        layout = text_origins if len(text_origins) >= 3 and not (has_content_visual or has_large_bg_pic or PERIOD.search(headline)) else None
        text_layouts.append((page, layout))

        if use_bg_overflow:
            warnings.append(f"第 {page} 页 useBgFill 形状大幅超出画布边界，旋转 Morph 时可能露出直边裁切穿帮。")
        if small_pics > 8:
            warnings.append(f"第 {page} 页包含 {small_pics} 张碎片小图，可合并或改用原生矢量。")

        has_timing = slide._element.find("p:timing", NS) is not None
        if has_timing:
            timing_pages += 1

        if any(k.startswith("!!fan_") for k in current):
            fan_pages.append(page)

        # 序幕预备态（仅第 1 页允许纯视觉无字预备态：含光圈/花瓣/折扇/双幕/舞台/视差锚点或第 2 页百叶揭幕）
        is_seed_opener = (
            page == 1
            and total_visible >= 3
            and (
                len(current) >= 2
                or next_trans_after_first == "blinds"
                or any(k.startswith(("!!petal-", "!!curtain-", "!!fan_", "!!stage-", "!!pframe-")) for k in current)
            )
        )
        if not native and not is_seed_opener:
            errors.append(f"第 {page} 页缺少可编辑文字、表格或图表。")

        transitions, hero_anchors = [], []
        trans_kind = _detect_transition(slide._element)
        if trans_kind == "blinds":
            blinds_pages.append(page)
            organic_primitives.add("bookend_blinds")
        if previous is not None:
            prior_page, prior = previous
            subject_pairs: list[dict] = []
            movement = []
            moving_pictures = []
            is_breath_fade = (
                trans_kind == "fade"
                and _deck_has_morph
                and total_visible >= 4
                and _deck_fade_count <= max(2, total_visible // 2)
            )
            if trans_kind in ("prism", "push", "wipe", "zoom", "blinds") or (
                trans_kind == "fade" and page == len(deck.slides) and has_timing and total_visible >= 4
            ) or is_breath_fade:
                rhythm_pairs += 1
                transition_kinds.add(trans_kind)
                if trans_kind == "fade":
                    fade_el = slide._element.find("p:transition/p:fade", NS)
                    if fade_el is not None and fade_el.get("thruBlk") in ("1", "true"):
                        warnings.append(
                            f"第 {prior_page}→{page} 页淡入淡出启用了 thruBlk=1（会经过黑屏闪帧），请改为 thruBlk=0 纯交叉淡化。"
                        )
                if trans_kind == "prism":
                    warnings.append(
                        f"第 {prior_page}→{page} 页使用 prism，请改用 Morph。百叶只用于首尾。"
                    )
                special = ((trans_kind == "blinds" and (len(pages) == 1 or len(pages) == total_visible-1)
                            and total_visible >= 4) or trans_kind == "fade")
                if strict_aesthetic and not special and not allow_static:
                    errors.append(f"第 {prior_page}→{page} 页为 {trans_kind}，默认首稿要求原生对象平滑转换。")
            elif trans_kind not in ("morph", "morph-char", "morph-word"):
                if not allow_static:
                    errors.append(f"第 {prior_page}→{page} 页缺少原生对象平滑转换。")
                transition_kinds.add(trans_kind)
            else:
                morph_pairs += 1
                is_char_or_word_morph = trans_kind in ("morph-char", "morph-word")
                transition_kinds.add(trans_kind)
                if is_char_or_word_morph:
                    transition_kinds.add("morph")
                page_rotated = False
                for name in sorted(current.keys() & prior.keys()):
                    m = _anchor_metrics(prior[name], current[name], deck.slide_width, deck.slide_height)
                    if m:
                        transitions.append(name)
                        if m["kind"] == "图片":
                            moving_pictures.append(name)
                        before, after = prior[name], current[name]
                        sem = analyze_morph_pair_semantics(name, before, after)
                        subject_pairs.append(sem)
                        text_changed = before.has_text_frame and after.has_text_frame and before.text != after.text
                        if sem["kind"] == "unit_mismatch":
                            pending.add(sem["note"])
                            warnings.append(f"第 {prior_page}→{page} 页 {sem['note']}。")
                        elif (
                            not is_char_or_word_morph
                            and sem["kind"] == "text_changed"
                            and text_changed
                            and before.text.strip()
                            and after.text.strip()
                        ):
                            pending.add(f"{name} 文字发生变化，请核对主体是否一致")
                        only_box = (before.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and not text_changed
                                    and before.left == after.left and before.top == after.top
                                    and before.rotation == after.rotation
                                    and before._element.txBody.xml == after._element.txBody.xml)
                        if only_box:
                            pending.add(f"{name} 仅文字框尺寸变化，请确认实际字形移动")
                        elif (m["hero"] or (is_char_or_word_morph and before.has_text_frame and after.has_text_frame)) and sem["kind"] != "unit_mismatch":
                            hero_anchors.append(name)
                            movement.append({"name": name, **m})
                        if m["rotated"]:
                            page_rotated = True
                            transition_kinds.add("morph+rotate")
                        if m["reshaped"]:
                            transition_kinds.add("morph+reshape")
                if not transitions and not is_char_or_word_morph:
                    if not allow_static:
                        errors.append(f"第 {prior_page}→{page} 页缺少同名、同类型且发生位移、缩放、旋转或裁剪的可见对象。")
                elif hero_anchors or is_char_or_word_morph:
                    hero_morph_count += 1
                else:
                    weak_text = all(current[n].shape_type == MSO_SHAPE_TYPE.TEXT_BOX for n in transitions)
                    conflict = next((pair["note"] for pair in subject_pairs if pair["kind"] == "unit_mismatch"), "")
                    block = strict_aesthetic and weak_text and not allow_static
                    if block or not conflict:
                        reason = conflict or f"仅检测到细轨、小对象或文字框变化（{', '.join(transitions)}），请核对可见主体"
                        (errors if block else warnings).append(f"第 {prior_page}→{page} 页 {reason}。")
                if page_rotated:
                    rotated_morph_pairs += 1

            morph_node = slide._element.find("mc:AlternateContent/mc:Choice/p:transition/p159:morph/..", NS)
            raw_duration = morph_node.get("{%s}dur" % NS["p14"], "") if morph_node is not None else ""
            pair_report.append({
                "from": prior_page,
                "to": page,
                "transition": trans_kind,
                "focus": max(movement, key=lambda m: m["area"], default=None),
                "movement": movement,
                "moving_pictures": moving_pictures,
                "turns": sorted({match[1] for name in transitions
                                 if (match := re.match(r"^!!turn-\d+-([a-z]+)-", name))}),
                "polarity_change": polarity_seq[-1][1] != polarity_seq[-2][1],
                "duration_ms": int(raw_duration) if raw_duration.isdecimal() else None,
                "moving": transitions,
                "subjects": hero_anchors,
                "subject_pairs": subject_pairs,
                "review": sorted(v for v in pending if "主体" in v or "字形" in v or "单位" in v),
            })
        pages.append({
            "page": page, "editable_items": len(native), "heading": headline,
            "title_placeholder": title_ph, "review": sorted(pending),
            "native_charts": sum(item.has_chart for item in native),
            "transition": trans_kind, "moved_anchors": transitions, "hero_anchors": hero_anchors,
        })
        previous = (page, current)

    if not pages:
        errors.append("没有可放映的幻灯片。")
    elif total_visible >= 2 and morph_pairs == 0 and not allow_static:
        errors.append("整套首稿须以原生对象平滑转换（Morph）为主干。")

    size_bytes = path.stat().st_size
    if size_bytes > 15_000_000:
        warnings.append(f"PPTX 体积 {size_bytes / 1_000_000:.1f} MB 偏大，建议压缩大图后试播。")

    # --- v2.3.0 反 AI 味全局门禁汇总 ---
    tw_hits = detect_tailwind_hexes(all_srgb_hexes)
    if len(tw_hits) >= 3:
        flag("tailwind-default-palette", f"出现 {len(tw_hits)} 个常用色值（{', '.join(tw_hits[:6])}），核对品牌与系列区分即可。")
    if tool_leak_hits:
        flag("tool-or-demo-leak", f"请清除工具或演示占位内容（{', '.join(tool_leak_hits[:6])}）。")
    if standalone_version_hits:
        flag("standalone-version-tag", f"孤立版本号（{', '.join(standalone_version_hits[:6])}）。保留产品版本，删除草稿号。")
    if small_body_pages:
        flag("small-body-font", f"正文低于 14pt（{', '.join(small_body_pages[:6])}）。1920×1080 下请用至少 28px。")
    # 只在连续可见页复用多处正文起点时合报，忽略单一页眉、母版和图表。
    run = []
    for p, layout in [*text_layouts, (0, None)]:
        if run and not similar(run[0][1], layout):
            if len(run) >= 3:
                numbers = [str(n) for n, _ in run]
                flag("repeated-text-layout", f"P{', P'.join(numbers)} 正文位置连续相似。若非同类对照或指定模板，按材料改成算式、图解或原话等。")
            run = []
        if layout:
            run.append((p, layout))
    if len(three_card_pages) > 1:
        flag("repeated-three-card-layout", f"三卡并排骨架出现 {len(three_card_pages)} 页（P{', P'.join(map(str, three_card_pages))}）。同类对照和指定模板可保留，若只是分段，按内容关系重排。")
    for name, pts in floating_num_positions.items():
        if any(abs(a[1] - b[1]) >= .35 and abs(a[2] - b[2]) >= .30 for a, b in zip(pts, pts[1:])):
            flag("floating-decorative-index", f"装饰编号 {name} 跨页跳动，请固定位置或移除。")
    alt_run = max_alt = 1
    for (_, p1), (_, p2) in zip(polarity_seq, polarity_seq[1:]):
        alt_run = alt_run + 1 if p1 != p2 else 1
        max_alt = max(max_alt, alt_run)
    if max_alt >= 4:
        flag("mechanical-polarity-alternation", f"连续 {max_alt} 页深浅交替，建议按章节换底。")
    if short_notes_pages:
        flag("placeholder-notes", f"第 {', '.join(map(str, short_notes_pages[:6]))} 页备注不足 15 字，建议补讲解要点。")
    # --- v2.4.0 扩展确定性 Anti-Slop 与 2K 背景清晰度检测 ---
    pb_hits = sorted(all_srgb_hexes & AI_PURPLE_BLUE_HEXES)
    if len(pb_hits) >= 2:
        flag("ai-purple-gradient", f"紫蓝配色（{', '.join(pb_hits[:4])}），请核对品牌色与可读性。")
    if emoji_pages or total_emojis >= 5:
        detail = ", ".join(emoji_pages[:5]) if emoji_pages else f"全稿 {total_emojis} 枚"
        flag("emoji-spam", f"装饰性 Emoji 过多（{detail}），建议精简。")
    if wall_text_pages:
        flag("wall-of-text", f"文字密集（{', '.join(wall_text_pages[:5])}），建议提炼或拆页。")
    if cliche_name_hits:
        flag("ai-cliche-names", f"疑似占位名称（{', '.join(cliche_name_hits[:5])}），请核实来源。")
    if low_res_fullbleed_pages:
        warnings.append(
            f"全幅背景图分辨率低于 1080p（{', '.join(low_res_fullbleed_pages[:5])}），2K 屏投放建议升级至 >=2560×1440 高清素材。"
        )
    if low_contrast_native:
        uniq_lc = list(dict.fromkeys(low_contrast_native))
        flag("low-contrast-native-text", f"纯底原生文本对比度不足（{', '.join(uniq_lc[:5])}），请调整字色或底色。")
    if cjk_latin_sticky_hits >= 6:
        flag("cjk-latin-spacing", f"{cjk_latin_sticky_hits} 处中英文紧贴，建议加半角空格。")
    partial_hits = [o for o in layout_overlaps if o["kind"] == "text-partial-overlap"]
    if partial_hits:
        summary = "；".join(
            f"P{o['page']} {o['shape_a']}∩{o['shape_b']}({o['overlap_ratio']:.0%})"
            for o in partial_hits[:4]
        )
        flag("text-partial-overlap", f"检测到独立文本框部分重叠（{summary}），请调整版式间距或折行高度。")
    turn_hits = [o for o in layout_overlaps if o["kind"] == "turn-occludes-text"]
    if turn_hits:
        summary = "；".join(
            f"P{o['page']} {o['shape_a']}遮挡{o['shape_b']}({o['overlap_ratio']:.0%})"
            for o in turn_hits[:4]
        )
        flag("turn-occludes-text", f"前景翻页层遮挡正文（{summary}），请改用 z='behind' 或调整 slot/box 留白。")
    # --- v2.5.0 动效治理：反百叶滥用 & 反单一折扇单调套娃 ---
    mid_blinds = [p for p in blinds_pages if total_visible >= 5 and 3 <= p <= total_visible - 1]
    if len(blinds_pages) > 2 or mid_blinds:
        flag("overused-blinds", f"百叶 blinds 在 P{', P'.join(map(str, blinds_pages))}。限首尾共两次，中段用 Morph。")
    if len(fan_pages) >= 5:
        flag("monotonous-motion", f"{len(fan_pages)} 页使用折扇 folding_fan（P{', P'.join(map(str, fan_pages[:6]))}），请核对是否需要连续使用。")
    # --- v2.6.0/v2.9.0 尾页内容与场景必过红线 ---
    if slide_text_records:
        last_rec = slide_text_records[-1]
        last_page = last_rec["page"]
        last_txt = last_rec["text"]
        stripped_last = PAGE_NUM_STRIP_RE.sub(" ", last_txt).strip()
        compact_last = re.sub(r"\s+", "", stripped_last)

        # 1. 显式决策/答辩尾页原语内容完整性：单页/短稿/长稿统一生效，前缀无关且逐行匹配动作与负责人
        if last_rec["has_decision_empty"] or (last_rec["has_decision_prim"] and (
                last_rec["valid_decision_actions"] < 1 or last_rec["incomplete_decision_row"])):
            flag("finale-scene-mismatch", f"末页（P{last_page}）决策页有空动作行或缺少行动，请写 1–4 条具体动作。")
        if last_rec["has_defense_prim"] and (last_rec["has_defense_empty"] or
                last_rec["valid_defense_anchors"] < 1 or last_rec["incomplete_defense_anchor"]):
            flag("finale-scene-mismatch", f"末页（P{last_page}）答辩指标不完整。提供 1–3 项，每项含 value 与 label。")

        # 2. 多页稿（>=2 页，仅单页海报卡豁免）通用中英文致谢拦截 + 严谨业务/预算汇报尾页场景校验
        if total_visible >= 2:
            if stripped_last and len(compact_last) <= 48 and GENERIC_THANK_YOU_RE.fullmatch(stripped_last):
                flag("generic-thank-you-finale",
                     f"末页（P{last_page}）仅含通用致谢占位语（{stripped_last}），请按场景改用 smart_finale"
                     "（演讲→电影随笔 / 答辩→3项记忆锚 / 汇报→行动决策单）。")
            if "finale-scene-mismatch" not in anti_ai_flags:
                opening_ctx = " ".join(rec["text"] for rec in slide_text_records[: min(3, total_visible - 1)])
                if (
                    STRICT_BUSINESS_RE.search(opening_ctx)
                    and not NON_BUSINESS_EXEMPT_RE.search(opening_ctx)
                    and last_rec["valid_decision_actions"] < 1
                    and not DECISION_ACTION_SIGNAL_RE.search(stripped_last)
                ):
                    flag("finale-scene-mismatch",
                         f"末页（P{last_page}）缺少决策与行动。请补 1–4 条动作、负责人和时间，可用 smart_finale(mode='decision')。")

    craft_advisories.extend(
        collect_craft_advisories(
            flat_hierarchy_pages=flat_hierarchy_pages,
            cjk_families=cjk_families,
            latin_families=latin_families,
            accent_fill_hues=accent_fill_hues,
            nested_card_pages=nested_card_pages,
            cramped_pages=cramped_pages,
            flag_fn=flag,
        )
    )

    hero_ratio = round(hero_morph_count / max(1, morph_pairs), 3) if morph_pairs else 0.0
    if min_fullbleed_w is None:
        res_tier = "vector-only" if raster_images_checked == 0 else "partial-raster"
        meets_1080p = True
        meets_2k: bool | None = None
    elif min_fullbleed_w >= 2560:
        res_tier = "2k+"
        meets_1080p = True
        meets_2k = True
    elif min_fullbleed_w >= 1920:
        res_tier = "1080p-only"
        meets_1080p = True
        meets_2k = False
    else:
        res_tier = "below-1080p"
        meets_1080p = False
        meets_2k = False

    size_mb = round(size_bytes / 1_000_000, 2)
    size_within_budget = size_bytes <= 15_000_000
    no_fragmented_images = not any("碎片小图" in w for w in warnings)
    static_smoothness_pass = size_within_budget and no_fragmented_images

    quality = {
        "delivery_mode": mode,
        "motion_review": _motion_review(pair_report, flag) if not allow_static else {},
        "hero_morph_ratio": hero_ratio,
        "visible_pair_coverage": {
            "total": len(pair_report), "with_subject": hero_morph_count,
            "ratio": round(hero_morph_count / len(pair_report), 3) if pair_report else None,
            "without_subject": [[x["from"], x["to"]] for x in pair_report if not x["subjects"]],
            "pairs": pair_report,
        },
        "chart_integrity": chart_report,
        "background_risks": background_risks,
        "layout_overlaps": layout_overlaps,
        "typography_notes": audit_cjk_typography(slide_typo_inputs),
        "deck_rhythm": audit_deck_rhythm(slide_rhythm_inputs),
        "review_pages": [p["page"] for p in pages if p["review"]],
        "rotated_morph_pairs": rotated_morph_pairs,
        "rhythm_transitions": rhythm_pairs,
        "timing_pages": timing_pages,
        "transition_types": sorted(transition_kinds),
        "organic_primitives": sorted(organic_primitives),
        "anti_ai_flags": sorted(anti_ai_flags),
        "craft_advisories": craft_advisories,
        "media_files": media_files,
        "asset_resolution": {
            "raster_images_checked": raster_images_checked,
            "fullbleed_images_checked": fullbleed_images_checked,
            "min_source_width_px": min_source_w,
            "min_embedded_width_px": min_embedded_w,
            "min_fullbleed_width_px": min_fullbleed_w,
            "meets_1080p": meets_1080p,
            "meets_2k": meets_2k,
            "tier": res_tier,
            "below_2k_pages": below_2k_fullbleed_pages,
        },
        "static_precheck": {
            "size_mb": size_mb,
            "size_within_budget": size_within_budget,
            "no_fragmented_images": no_fragmented_images,
            "static_smoothness_pass": static_smoothness_pass,
        },
        "playback_telemetry": {
            "measured_fps": None,
            "status": "unmeasured",
            "note": "未在桌面 PowerPoint/WPS 实测真实放映帧率；以上仅代表静态包体与素材预检结果。",
        },
        # 向后兼容摘要字段：hi_res_2k_ready 严格要求 >=2560px（或纯矢量），1920px 不再冒充真 2K
        "size_mb": size_mb,
        "min_fullbleed_width_px": min_fullbleed_w,
        "hi_res_2k_ready": (min_fullbleed_w is None or min_fullbleed_w >= 2560),
        "fps120_ready": static_smoothness_pass,
    }
    rule_tiers = {
        "blocking": sorted(anti_ai_flags & BLOCKING_AESTHETIC_FLAGS),
        "advisory": sorted(anti_ai_flags - BLOCKING_AESTHETIC_FLAGS),
    }
    return {
        "ok": not errors, "sha256": sha256(path.read_bytes()).hexdigest(),
        "delivery_mode": mode,
        "visible_slides": len(pages), "media_relations": len(media),
        "strict_aesthetic": strict_aesthetic, "rule_tiers": rule_tiers,
        "quality": quality, "warnings": warnings, "pages": pages, "errors": errors,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--compact", action="store_true", help="输出单行精简摘要，降低上下文 Token 消耗")
    parser.add_argument(
        "--strict-aesthetic",
        action="store_true",
        help="严格核对正文、颜色对比、可见性、内容与跨页联动，风格偏好只提示",
    )
    parser.add_argument(
        "--delivery-mode",
        choices=("auto", "motion", "static", "template"),
        default="auto",
        help="auto/motion 核验跨页对象联动；static/template 保留静态稿与原模板边界，不强制要求 Morph",
    )
    args = parser.parse_args()
    result = audit(args.pptx, strict_aesthetic=args.strict_aesthetic, delivery_mode=args.delivery_mode)
    if args.compact:
        result["quality"]["visible_pair_coverage"].pop("pairs", None)
        slim = {
            "ok": result["ok"], "slides": result["visible_slides"],
            "rule_tiers": result["rule_tiers"],
            "quality": result["quality"], "warnings": result["warnings"], "errors": result["errors"],
        }
        print(json.dumps(slim, ensure_ascii=False))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["ok"] else 2)


if __name__ == "__main__":
    main()
