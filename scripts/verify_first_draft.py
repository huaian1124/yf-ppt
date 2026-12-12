"""验收常规 PPTX 首稿的原生内容、多样化转场、主角级 Morph 显著度与 120fps 高刷性能。"""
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
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
from motion_kit.palette import AI_PURPLE_BLUE_HEXES, detect_tailwind_hexes, wcag_contrast, hex_to_oklch

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
MEDIA_TYPES = {"audio", "video", "media"}
MEDIA_NODES = MEDIA_TYPES | {"audioFile", "videoFile", "snd"}
TOOL_LEAK_RE = re.compile(
    r"(?i)\b(?:yf-?ppt|placeholder|todo)\b|"
    r"(?<!product\s)(?<!live\s)(?<!tech\s)(?<!feature\s)\bdemo\b(?!\s*day\b)|"
    r"(?:模板|工具|版本|极简)自测|自测\s*[·:：]|极简样例|待补充|占位文字|"
    r"\bv\d+\.\d+\.\d+\s*(?:内部)?(?:草稿|自测|测试版|样例|模板|demo)\b|"
    r"(?:yf-?ppt|技能|模板|草稿|自测)[^\n]{0,12}\bv\d+\.\d+\.\d+\b"
)
STANDALONE_SEMVER_RE = re.compile(r"(?i)\bv\d+\.\d+\.\d+\b")
SRC_SIZE_TAG_RE = re.compile(r"\byf-src-size=(\d+)x(\d+)\b")
EFF_SIZE_TAG_RE = re.compile(r"\byf-eff-size=(\d+)x(\d+)\b")
FINALE_DESCR_RE = re.compile(r"\byf-finale=(decision|defense);role=([a-z-]+)(?:;idx=(\d+))?")
EMPTY_ACTION_PLACEHOLDER_RE = re.compile(r"未提供有效行动项|待补充具体行动项")
EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u26FF\u2700-\u27BF]")
CLICHE_NAME_RE = re.compile(
    r"(?i)\b(?:sarah\s+chen|marcus\s+chen|alex\s+rivera|emily\s+zhang|elena\s+rostova|john\s+doe|jane\s+doe|acme\s+corp|techcorp|innovatex)\b|某某科技|示例有限公司"
)
# 中英盘古空格检测：仅匹配中文与 3+ 字母英文单词紧密粘连（天然豁免 AI/3C/ROS2/1080p/2026年 等工程写法）
CJK_LATIN_STICKY_RE = re.compile(r"[\u4e00-\u9fff][A-Za-z]{3,}(?![0-9])|(?<![A-Za-z0-9])[A-Za-z]{3,}[\u4e00-\u9fff]")
CN_STEP_MAP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_STEP_RE = re.compile(r"第([一二三四五六七八九\d])[步章]")
# v2.6.0 尾页防呆门禁：通用干瘪致谢页 + 严谨业务汇报误套抒情/空白尾页
GENERIC_THANK_YOU_RE = re.compile(
    r"(?i)^(?:感谢(?:观看|聆听|各位|大家|评委|老师|指导|支持)?|谢谢(?:大家|观看|聆听|各位|评委)?|"
    r"敬请(?:批评)?指正|批评指正|汇报完毕|演示完毕|报告完毕|"
    r"thank\s*you(?:\s*(?:all|very\s*much|for\s*(?:watching|listening)))?|"
    r"thanks(?:\s*for\s*(?:watching|listening))?|q\s*&\s*a|the\s*end)[!！。.\s·—\-]*$"
)
PAGE_NUM_STRIP_RE = re.compile(r"(?i)(?:^|[\s·|—\-])(?:p\s*\d+|0?\d+\s*/\s*0?\d+|第\s*\d+\s*页)(?=$|[\s·|—\-])")
STRICT_BUSINESS_RE = re.compile(
    r"(?i)立项|预算|季度复盘|月度复盘|半年度复盘|年度经营|财报|架构评审|方案评审|需求评审|经营分析|运营复盘|排期评审|"
    r"\b(?:okr|kpi|budget|q[1-4]\s*review|roadmap\s*review|launch\s*plan)\b"
)
NON_BUSINESS_EXEMPT_RE = re.compile(
    r"(?i)答辩|论文|毕设|毕业设计|职业规划|大赛|竞赛|竞聘|发布会|品牌故事|演讲|盛典|\b(?:thesis|defense|keynote|ted|manifesto)\b"
)
# 业务决策尾页必须命中实质行动/决策语义词，孤立日期（如 04/04 或 5月）不得单独充当行动证据
DECISION_ACTION_SIGNAL_RE = re.compile(
    r"(?i)下一步|行动|负责|节点|排期|拍板|决策|审批|预算|里程碑|推进|计划|落地|风险|诉求|结论|"
    r"\b(?:next\s*steps?|action|owner|due|eta|decision|milestone)\b"
)
# v2.7.0 统一必过红线与审美建议分层：以下 7 项在默认首稿构建（first-draft）与 --strict-aesthetic 中强制阻断
BLOCKING_AESTHETIC_FLAGS = frozenset({
    "tailwind-default-palette",
    "tool-or-demo-leak",
    "small-body-font",
    "ai-cliche-names",
    "low-contrast-native-text",
    "generic-thank-you-finale",
    "finale-scene-mismatch",
})


def hidden(shape):
    return bool(shape._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"))


def editable_items(shapes):
    for shape in shapes:
        if hidden(shape):
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from editable_items(shape.shapes)
        elif shape.has_chart or shape.has_table or (shape.has_text_frame and shape.text.strip()):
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


def _anchor_metrics(old, new, width, height):
    """计算同名对象相邻页的运动特征与主角显著度。"""
    if old.shape_type != new.shape_type or old.has_chart or new.has_chart:
        return None

    def visible(shape):
        return (not hidden(shape) and shape.left < width and shape.top < height
                and shape.left + shape.width > 0 and shape.top + shape.height > 0
                and shape.width > 0 and shape.height > 0)

    if not (visible(old) or visible(new)):
        return None
    xshift = max(abs(old.left - new.left), abs(old.width - new.width)) * 1920 / width
    yshift = max(abs(old.top - new.top), abs(old.height - new.height)) * 1080 / height
    turn = abs((old.rotation - new.rotation + 180) % 360 - 180)
    crop = max(abs(getattr(old, name, 0) - getattr(new, name, 0))
               for name in ("crop_left", "crop_right", "crop_top", "crop_bottom"))
    moved = max(xshift, yshift) >= 3 or turn >= 0.5 or crop >= 0.003
    if not moved:
        return None

    canvas_area = max(1, width * height)
    area_ratio = max(old.width * old.height, new.width * new.height) / canvas_area
    aspect_old = old.width / max(1, old.height)
    aspect_new = new.width / max(1, new.height)
    is_thin_rail = area_ratio < 0.006 or min(max(aspect_old, 1 / max(0.001, aspect_old)),
                                             max(aspect_new, 1 / max(0.001, aspect_new))) > 14
    scale_ratio = max(
        max(old.width, new.width) / max(1, min(old.width, new.width)),
        max(old.height, new.height) / max(1, min(old.height, new.height)),
    )
    aspect_change = max(aspect_old, aspect_new) / max(0.001, min(aspect_old, aspect_new))
    is_hero = (not is_thin_rail) and (area_ratio >= 0.015 or turn >= 15.0 or scale_ratio >= 1.15 or aspect_change >= 1.25)
    return {"moved": True, "hero": is_hero, "rotated": turn >= 10.0, "reshaped": aspect_change >= 1.25}


def moves(old, new, width, height):
    return _anchor_metrics(old, new, width, height) is not None


def _detect_transition(slide_el) -> str:
    if any(m.get("option", "byObject") == "byObject"
           for m in slide_el.findall("mc:AlternateContent/mc:Choice/p:transition/p159:morph", NS)):
        return "morph"
    if slide_el.findall("mc:AlternateContent/mc:Choice/p:transition/p14:prism", NS):
        return "prism"
    trans = slide_el.find("p:transition", NS)
    if trans is not None:
        for child in trans:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag in ("push", "wipe", "zoom", "fade", "blinds"):
                return tag
    return "none"


def _slide_polarity(slide, slide_w: int, slide_h: int) -> str:
    """结合原生背景实色或全画布底板矩形推导单页深/浅极性。"""
    bg_hex = None
    bg_clr = slide._element.find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
    if bg_clr is not None and bg_clr.get("val"):
        bg_hex = bg_clr.get("val")
    for sh in slide.shapes:
        if sh.left <= slide_w * 0.02 and sh.top <= slide_h * 0.02 and sh.width >= slide_w * 0.94 and sh.height >= slide_h * 0.94:
            if sh._element.tag.endswith("}sp") and not (sh.has_text_frame and sh.text.strip()):
                c = sh._element.find("p:spPr/a:solidFill/a:srgbClr", NS)
                if c is not None and c.get("val"):
                    bg_hex = c.get("val")
                    break
    if not bg_hex:
        return "dark"
    return "dark" if hex_to_oklch(bg_hex)[0] < 0.50 else "light"


def _has_three_equal_cards(slide, slide_w: int, slide_h: int) -> bool:
    """检测同页是否存在 3 张等宽水平并排卡片骨架。"""
    cards = []
    for sh in slide.shapes:
        if hidden(sh) or sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh.name.startswith("!!"):
            continue
        if not sh._element.tag.endswith("}sp"):
            continue
        wr, hr = sh.width / max(1, slide_w), sh.height / max(1, slide_h)
        if 0.17 <= wr <= 0.36 and 0.18 <= hr <= 0.72:
            # 跳过纯无填充纯文本框（只抓带底色/描边的卡片容器）
            sp_pr = sh._element.find("p:spPr", NS)
            has_box = sp_pr is not None and (
                sp_pr.find("a:solidFill", NS) is not None
                or sp_pr.find("a:gradFill", NS) is not None
                or sp_pr.find("a:ln/a:solidFill", NS) is not None
            )
            if has_box:
                cards.append((sh.left, sh.top, sh.width, sh.height))
    if len(cards) < 3:
        return False
    for i, (_, top_i, w_i, _) in enumerate(cards):
        group = [
            c for c in cards
            if abs(c[1] - top_i) <= slide_h * 0.05 and abs(c[2] - w_i) <= max(1, w_i) * 0.12
        ]
        # 去重重叠边框（按 X 坐标相距 >= 0.12W）
        xs = sorted(g[0] for g in group)
        distinct = 0
        last_x = -slide_w
        for x in xs:
            if x - last_x >= slide_w * 0.12:
                distinct += 1
                last_x = x
        if distinct == 3:
            return True
    return False


def audit(path: Path, *, strict_aesthetic: bool = False):
    deck = Presentation(path)
    errors, warnings, pages = [], [], []
    anti_ai_flags: set[str] = set()
    previous = None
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
        native = list(editable_items(slide.shapes))
        current = {}
        use_bg_overflow = False
        small_pics = 0
        slide_texts: list[str] = []
        body_pts: list[float] = []
        max_title_pt = 0.0
        dec_nums_on_page: set[int] = set()
        has_content_visual = False
        page_emojis = 0
        page_body_chars = 0
        page_max_box_chars = 0
        # 采集幻灯片纯底色与是否含全幅照片（仅在明确纯色背景上执行静态 WCAG 实测，避免照片/渐变误报）
        slide_solid_bg: str | None = None
        bg_el = slide._element.find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
        if bg_el is not None and bg_el.get("val"):
            slide_solid_bg = bg_el.get("val").strip().upper()
        leaf_shapes = list(_iter_leaf_shapes_with_bounds(slide.shapes))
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
        for shape, abs_l, abs_t, abs_w, abs_h in leaf_shapes:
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
            if shape.has_table:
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
                        if compact_cell <= 2:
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
                    if not is_footer_or_header:
                        page_body_chars += compact_len
                        page_max_box_chars = max(page_max_box_chars, compact_len)
                    is_pure_2d_num = bool(re.fullmatch(r"0?[1-9]", txt_clean))
                    is_page_num_only = not PAGE_NUM_STRIP_RE.sub("", txt_clean).strip()
                    sh_fill_el = shape._element.find("./p:spPr/a:solidFill/a:srgbClr", NS)
                    sh_fill_alpha = shape._element.find("./p:spPr/a:solidFill/a:srgbClr/a:alpha", NS)
                    is_short_badge = (sh_fill_el is not None and compact_len <= 4)
                    # 按版面角色豁免页眉/页脚/纯页码/单二字编号/极短实色胶囊标签，不再用 >=8 字符放过短正文
                    exempt_font_floor = is_footer_or_header or is_page_num_only or is_pure_2d_num or compact_len <= 2 or is_short_badge
                    for p_obj in shape.text_frame.paragraphs:
                        for r_obj in p_obj.runs:
                            rtxt = (r_obj.text or "").strip()
                            if not rtxt:
                                continue
                            pt_val = _effective_run_font_pt(r_obj, p_obj, shape, slide)
                            if pt_val is None:
                                continue
                            max_title_pt = max(max_title_pt, pt_val)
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
                            # Apple HIG 静态 WCAG 实测：仅检查实色填充容器内文字或无大照片纯色底幻灯片上的显式文字
                            eff_bg: str | None = None
                            if sh_fill_el is not None and sh_fill_el.get("val") and sh_fill_alpha is None:
                                eff_bg = sh_fill_el.get("val").strip().upper()
                            elif slide_solid_bg and not has_large_bg_pic and sh_fill_el is None:
                                eff_bg = slide_solid_bg
                            r_clr_el = r_obj._r.find("./a:rPr/a:solidFill/a:srgbClr", NS)
                            r_clr_alpha = r_obj._r.find("./a:rPr/a:solidFill/a:srgbClr/a:alpha", NS)
                            if eff_bg and r_clr_el is not None and r_clr_el.get("val") and r_clr_alpha is None and len(rtxt) >= 4:
                                fg_hex = r_clr_el.get("val").strip().upper()
                                floor = 3.0 if (pt_val >= 18.0 or bool(r_obj.font.bold and pt_val >= 14.0)) else 4.5
                                ratio = wcag_contrast(fg_hex, eff_bg)
                                if ratio < floor and not (sh_fill_el is None and any(
                                    other is not shape and other.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
                                    and ol <= abs_l + abs_w * 0.5 <= ol + ow
                                    and ot <= abs_t + abs_h * 0.5 <= ot + oh
                                    and other._element.find("./p:spPr/a:solidFill/a:srgbClr", NS) is not None
                                    for other, ol, ot, ow, oh in leaf_shapes
                                )):
                                    low_contrast_native.append(f"P{page}({ratio:.2f}:1<{floor:.1f}:1)")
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
        # 内容页空洞/缺具象信息锚点检查（跳过封面/序幕/目录及末两页收尾）
        is_middle_content = total_visible >= 5 and 3 <= page <= total_visible - 2 and ("目录" not in joined_txt)
        if is_middle_content and not has_content_visual and not re.search(r"\d", joined_txt):
            anti_ai_flags.add("abstract-no-evidence")
            warnings.append(f"第 {page} 页既无图表/实景图也无具体数字，易显得空泛口号化，建议补入真实数据或案例。")

        if use_bg_overflow:
            warnings.append(f"第 {page} 页 useBgFill 形状大幅超出画布边界，旋转 Morph 时可能露出直边裁切穿帮。")
        if small_pics > 8:
            warnings.append(f"第 {page} 页包含 {small_pics} 张碎片小图，建议合并或改用原生矢量以保障 120fps 流畅度。")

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
            if trans_kind in ("prism", "push", "wipe", "zoom", "blinds") or (
                trans_kind == "fade" and page == len(deck.slides) and has_timing and total_visible >= 4
            ):
                rhythm_pairs += 1
                transition_kinds.add(trans_kind)
                if trans_kind == "prism":
                    warnings.append(
                        f"第 {prior_page}→{page} 页使用了硬盒式 prism 3D 转场，建议改用有机平滑 Morph（accordion_deck/stage_anchor/parallax_frame/depth_rail/wheel_anchor）或仅在首尾使用 bookend_blinds。"
                    )
            else:
                if trans_kind != "morph":
                    errors.append(f"第 {prior_page}→{page} 页缺少原生对象平滑转换。")
                morph_pairs += 1
                transition_kinds.add("morph")
                page_rotated = False
                for name in sorted(current.keys() & prior.keys()):
                    m = _anchor_metrics(prior[name], current[name], deck.slide_width, deck.slide_height)
                    if m:
                        transitions.append(name)
                        if m["hero"]:
                            hero_anchors.append(name)
                        if m["rotated"]:
                            page_rotated = True
                            transition_kinds.add("morph+rotate")
                        if m["reshaped"]:
                            transition_kinds.add("morph+reshape")
                if not transitions:
                    errors.append(f"第 {prior_page}→{page} 页缺少同名、同类型且发生位移、缩放、旋转或裁剪的可见对象。")
                elif hero_anchors:
                    hero_morph_count += 1
                else:
                    warnings.append(f"第 {prior_page}→{page} 页仅靠细轨/小对象过检（{', '.join(transitions)}），建议增加主角级联动锚点。")
                if page_rotated:
                    rotated_morph_pairs += 1

        pages.append({
            "page": page, "editable_items": len(native),
            "native_charts": sum(item.has_chart for item in native),
            "transition": trans_kind, "moved_anchors": transitions, "hero_anchors": hero_anchors,
        })
        previous = (page, current)

    if not pages:
        errors.append("没有可放映的幻灯片。")
    elif total_visible >= 2 and morph_pairs == 0:
        errors.append("整套首稿须以原生对象平滑转换（Morph）为主干。")

    size_bytes = path.stat().st_size
    if size_bytes > 15_000_000:
        warnings.append(f"PPTX 体积 {size_bytes / 1_000_000:.1f} MB 偏大，建议压缩大图以保障 120fps 顺滑放映。")

    # --- v2.3.0 反 AI 味全局门禁汇总 ---
    tw_hits = detect_tailwind_hexes(all_srgb_hexes)
    if len(tw_hits) >= 3:
        anti_ai_flags.add("tailwind-default-palette")
        msg = f"检测到 {len(tw_hits)} 个 Tailwind 默认原值色（{', '.join(tw_hits[:6])}），易显 AI 模板感，建议改用 OKLCH 策展色板由主色动态衍生中性色。"
        (errors if strict_aesthetic else warnings).append(msg)
    if tool_leak_hits:
        anti_ai_flags.add("tool-or-demo-leak")
        msg = f"检测到工具名/版本号/DEMO 占位痕迹（{', '.join(tool_leak_hits[:6])}），正式交付前须清除。"
        (errors if strict_aesthetic else warnings).append(msg)
    if standalone_version_hits:
        anti_ai_flags.add("standalone-version-tag")
        warnings.append(
            f"检测到孤立版本号（{', '.join(standalone_version_hits[:6])}）；如为合法产品/固件版本号可忽略，若属工具草稿号请清除。"
        )
    if small_body_pages:
        anti_ai_flags.add("small-body-font")
        msg = f"正文出现低于 14pt 投影可读下限的文本（{', '.join(small_body_pages[:6])}）；1920×1080 下 1px=0.5pt，HTML 正文须 >=28px。"
        (errors if strict_aesthetic else warnings).append(msg)
    if len(three_card_pages) > 1:
        anti_ai_flags.add("repeated-three-card-layout")
        warnings.append(f"三卡并排骨架出现 {len(three_card_pages)} 页（P{', P'.join(map(str, three_card_pages))}），建议全稿上限 1 页，其余改为数据图/时间轴/左右图文。")
    for name, pts in floating_num_positions.items():
        if len(pts) >= 2:
            jumps = sum(1 for a, b in zip(pts, pts[1:]) if abs(a[1] - b[1]) >= 0.35 and abs(a[2] - b[2]) >= 0.30)
            if jumps >= 1:
                anti_ai_flags.add("floating-decorative-index")
                warnings.append(f"装饰大数字锚点 {name} 在画布四角跨页跳动，建议默认关闭或固定位置并与章节编号严格一致。")
    if len(polarity_seq) >= 4:
        alt_run = 1
        max_alt = 1
        for (_, p1), (_, p2) in zip(polarity_seq, polarity_seq[1:]):
            if p1 != p2:
                alt_run += 1
                max_alt = max(max_alt, alt_run)
            else:
                alt_run = 1
        if max_alt >= 4:
            anti_ai_flags.add("mechanical-polarity-alternation")
            warnings.append(f"检测到连续 {max_alt} 页深浅底色机械逐页交替，建议改为按章节切换极性。")
    if short_notes_pages:
        anti_ai_flags.add("placeholder-notes")
        warnings.append(f"第 {', '.join(map(str, short_notes_pages[:6]))} 页讲者备注过短（<15字），请替换为实用口播要点。")
    # --- v2.4.0 扩展确定性 Anti-Slop 与 2K 背景清晰度检测 ---
    pb_hits = sorted(all_srgb_hexes & AI_PURPLE_BLUE_HEXES)
    if len(pb_hits) >= 2:
        anti_ai_flags.add("ai-purple-gradient")
        warnings.append(f"检测到 AI 紫蓝默认科技配色（{', '.join(pb_hits[:4])}），建议改用克制策展色板。")
    if emoji_pages or total_emojis >= 5:
        anti_ai_flags.add("emoji-spam")
        detail = ", ".join(emoji_pages[:5]) if emoji_pages else f"全稿 {total_emojis} 枚"
        warnings.append(f"检测到装饰性 Emoji 刷屏（{detail}），正式汇报建议改用编号/几何锚点替代。")
    if wall_text_pages:
        anti_ai_flags.add("wall-of-text")
        warnings.append(f"检测到高密度文字墙（{', '.join(wall_text_pages[:5])}），建议精炼为要点或拆分图表。")
    if cliche_name_hits:
        anti_ai_flags.add("ai-cliche-names")
        msg = f"检测到 AI 模板假名/假公司占位（{', '.join(cliche_name_hits[:5])}），请替换为真实或本土自然名称。"
        (errors if strict_aesthetic else warnings).append(msg)
    if low_res_fullbleed_pages:
        warnings.append(
            f"全幅背景图分辨率低于 1080p（{', '.join(low_res_fullbleed_pages[:5])}），2K 屏投放建议升级至 >=2560×1440 高清素材。"
        )
    if low_contrast_native:
        anti_ai_flags.add("low-contrast-native-text")
        uniq_lc = list(dict.fromkeys(low_contrast_native))
        msg = f"检测到纯底原生文本 WCAG 对比度不足（{', '.join(uniq_lc[:5])}），建议用 palette.ensure_contrast_hex 校准至 >=4.5:1。"
        (errors if strict_aesthetic else warnings).append(msg)
    if cjk_latin_sticky_hits >= 6:
        anti_ai_flags.add("cjk-latin-spacing")
        warnings.append(f"检测到 {cjk_latin_sticky_hits} 处中英文词紧密粘连，建议在中英文之间加半角空格提升阅读呼吸感。")
    # --- v2.5.0 动效治理：反百叶滥用 & 反单一折扇单调套娃 ---
    mid_blinds = [p for p in blinds_pages if total_visible >= 5 and 3 <= p <= total_visible - 1]
    if len(blinds_pages) > 2 or mid_blinds:
        anti_ai_flags.add("overused-blinds")
        warnings.append(
            f"百叶切换 blinds 出现于 P{', P'.join(map(str, blinds_pages))}，建议仅用于首幕揭幕与终章幕落（全稿 <=2 次），中段改用原生 Morph。"
        )
    if len(fan_pages) >= 5:
        anti_ai_flags.add("monotonous-motion")
        warnings.append(
            f"折扇原语 folding_fan 在全稿跨 {len(fan_pages)} 页高频出现（P{', P'.join(map(str, fan_pages[:6]))}），易显单调套路，建议按题材改用 depth_rail / accordion_deck / stage_anchor / parallax_frame。"
        )
    # --- v2.6.0/v2.9.0 尾页内容与场景必过红线 ---
    if slide_text_records:
        last_rec = slide_text_records[-1]
        last_page = last_rec["page"]
        last_txt = last_rec["text"]
        stripped_last = PAGE_NUM_STRIP_RE.sub(" ", last_txt).strip()
        compact_last = re.sub(r"\s+", "", stripped_last)

        # 1. 显式决策/答辩尾页原语内容完整性：单页/短稿/长稿统一生效，前缀无关且逐行匹配动作与负责人
        explicit_finale_failed = False
        if (
            last_rec["has_decision_empty"]
            or (
                last_rec["has_decision_prim"]
                and (last_rec["valid_decision_actions"] < 1 or last_rec["incomplete_decision_row"])
            )
        ):
            explicit_finale_failed = True
            anti_ai_flags.add("finale-scene-mismatch")
            msg = (
                f"末页（P{last_page}）启用了业务决策尾页版式但缺少有效行动内容或存在空动作行（须提供 1–4 条每行均含具体动作的行动项）。"
            )
            (errors if strict_aesthetic else warnings).append(msg)
        if last_rec["has_defense_prim"] and (
            last_rec["has_defense_empty"]
            or last_rec["valid_defense_anchors"] < 1
            or last_rec["incomplete_defense_anchor"]
        ):
            explicit_finale_failed = True
            anti_ai_flags.add("finale-scene-mismatch")
            msg = (
                f"末页（P{last_page}）启用了答辩记忆锚尾页版式但缺少完整指标锚点（须提供 1–3 项同时含 value 与 label 的指标）。"
            )
            (errors if strict_aesthetic else warnings).append(msg)

        # 2. 多页稿（>=2 页，仅单页海报卡豁免）通用中英文致谢拦截 + 严谨业务/预算汇报尾页场景校验
        if total_visible >= 2:
            if stripped_last and len(compact_last) <= 48 and GENERIC_THANK_YOU_RE.fullmatch(stripped_last):
                anti_ai_flags.add("generic-thank-you-finale")
                msg = (
                    f"末页（P{last_page}）仅含通用致谢占位语（{stripped_last}），请按场景改用 smart_finale"
                    "（演讲→电影随笔 / 答辩→3项记忆锚 / 汇报→行动决策单）。"
                )
                (errors if strict_aesthetic else warnings).append(msg)
            if not explicit_finale_failed:
                opening_ctx = " ".join(rec["text"] for rec in slide_text_records[: min(3, total_visible - 1)])
                if (
                    STRICT_BUSINESS_RE.search(opening_ctx)
                    and not NON_BUSINESS_EXEMPT_RE.search(opening_ctx)
                    and last_rec["valid_decision_actions"] < 1
                    and not DECISION_ACTION_SIGNAL_RE.search(stripped_last)
                ):
                    anti_ai_flags.add("finale-scene-mismatch")
                    msg = (
                        f"检测到严谨业务/评审汇报题材，但末页（P{last_page}）缺少拍板结论与下一步行动（具体动作/负责人/节点），"
                        "疑似误套抒情或空泛尾页；请改用 smart_finale(mode='decision') 并填入 1–4 条真实行动项。"
                    )
                    (errors if strict_aesthetic else warnings).append(msg)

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
        "hero_morph_ratio": hero_ratio,
        "rotated_morph_pairs": rotated_morph_pairs,
        "rhythm_transitions": rhythm_pairs,
        "timing_pages": timing_pages,
        "transition_types": sorted(transition_kinds),
        "organic_primitives": sorted(organic_primitives),
        "anti_ai_flags": sorted(anti_ai_flags),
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
        help="将 7 项必过红线（Tailwind 色/工具痕迹/正文<14pt/AI假名/WCAG不足/干瘪感谢页/业务尾页错配）升级为阻断错误",
    )
    args = parser.parse_args()
    result = audit(args.pptx, strict_aesthetic=args.strict_aesthetic)
    if args.compact:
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
