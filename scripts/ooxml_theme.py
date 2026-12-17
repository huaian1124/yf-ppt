"""OOXML 真主题写入（theme1.xml）与官方 .pptx 模板母版解析/直注引擎。

设计原则：
1. inspect_template_master 仅依赖 Python 标准库（zipfile + ElementTree），兼容 python -S，
   流式限制单条与全包累计解压大小及压缩比，防御 ZIP 炸弹与 XML 实体扩展；
2. 统一采用与全仓一致的 144 DPI 坐标基准（EMU_PER_PX = 6350.0，16:9 = 1920x1080）；
3. 严格按 presentation.xml.rels -> slideMaster -> p:sldLayoutIdLst 与 theme 关系解析，
   按 ECMA-376 CT_FontCollection 顺序写入 <a:latin>/<a:ea>/<a:cs>/<a:font>；
4. 清空模板示例页时同步清理 p:custShowLst 与无效关系，保留母版 LOGO、页眉、页脚与主题色。
"""
from __future__ import annotations

from pathlib import Path
import re
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

# 与 engine/scripts/html_to_pptx.py 保持单一坐标真源（12192000 / 1920 = 6350 EMU/px）
EMU_PER_PX = 6350.0
_MAX_XML_ENTRY_BYTES = 5 * 1024 * 1024
_MAX_ARCHIVE_UNCOMPRESSED_BYTES = 32 * 1024 * 1024
_MAX_COMPRESSION_RATIO = 100.0
_READ_CHUNK_BYTES = 65536

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_THEME_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
_MASTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
_LAYOUT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"

_HEX_CLEAN_RE = re.compile(r"^[0-9A-F]{6}$")
_UNSAFE_XML_DECL_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)


def _norm_hex(raw: str | None, fallback: str = "1D1916") -> str:
    s = str(raw or "").strip().lstrip("#").upper()
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    return s if _HEX_CLEAN_RE.match(s) else fallback.lstrip("#").upper()


def _hex_luma(hx: str) -> float:
    h = _norm_hex(hx, "FFFFFF")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


class _SafeZipBudget:
    """全包累计流式解压预算（防伪造 file_size 头与多条目累计 ZIP 炸弹）。"""

    def __init__(self, max_total: int = _MAX_ARCHIVE_UNCOMPRESSED_BYTES) -> None:
        self.max_total = max_total
        self.used = 0

    def read_xml(self, zf: zipfile.ZipFile, member: str) -> ET.Element | None:
        try:
            info = zf.getinfo(member)
        except KeyError:
            return None
        if info.file_size > _MAX_XML_ENTRY_BYTES:
            raise ValueError(f"PPTX 内部 XML 条目过大（>{_MAX_XML_ENTRY_BYTES} 字节）：{member}")
        if info.compress_size > 0 and info.file_size > 65536:
            if (info.file_size / info.compress_size) > _MAX_COMPRESSION_RATIO:
                raise ValueError(f"PPTX 内部条目压缩比异常（疑似 ZIP 炸弹）：{member}")

        chunks: list[bytes] = []
        entry_read = 0
        with zf.open(info, "r") as stream:
            while True:
                buf = stream.read(_READ_CHUNK_BYTES)
                if not buf:
                    break
                entry_read += len(buf)
                self.used += len(buf)
                if entry_read > _MAX_XML_ENTRY_BYTES:
                    raise ValueError(f"PPTX 内部 XML 实际解压超限（>{_MAX_XML_ENTRY_BYTES} 字节）：{member}")
                if self.used > self.max_total:
                    raise ValueError(f"PPTX 全包累计解压超限（>{self.max_total} 字节）：{member}")
                if info.compress_size > 0 and entry_read > 65536 and (entry_read / info.compress_size) > _MAX_COMPRESSION_RATIO:
                    raise ValueError(f"PPTX 实际解压压缩比异常（疑似 ZIP 炸弹）：{member}")
                chunks.append(buf)
        data = b"".join(chunks)
        if _UNSAFE_XML_DECL_RE.search(data[:4096]):
            raise ValueError(f"PPTX 内部 XML 包含被禁止的 DOCTYPE/ENTITY 声明：{member}")
        try:
            return ET.fromstring(data)
        except ET.ParseError as exc:
            raise ValueError(f"PPTX 内部 XML 损坏（{member}）：{exc}") from exc


def _resolve_zip_target(base_part: str, target: str) -> str:
    clean = str(target or "").replace("\\", "/")
    if clean.startswith("/"):
        return clean.lstrip("/")
    parent = base_part.rsplit("/", 1)[0] if "/" in base_part else ""
    parts = [p for p in f"{parent}/{clean}".split("/") if p and p != "."]
    resolved: list[str] = []
    for part in parts:
        if part == "..":
            if resolved:
                resolved.pop()
        else:
            resolved.append(part)
    return "/".join(resolved)


def _rels_path_for(part_path: str) -> str:
    if "/" in part_path:
        parent, name = part_path.rsplit("/", 1)
        return f"{parent}/_rels/{name}.rels"
    return f"_rels/{part_path}.rels"


def _load_rels(zf: zipfile.ZipFile, budget: _SafeZipBudget, part_path: str) -> dict[str, tuple[str, str]]:
    """返回 {rId: (relType, resolved_target_path)}。"""
    rels_root = budget.read_xml(zf, _rels_path_for(part_path))
    if rels_root is None:
        return {}
    mapping: dict[str, tuple[str, str]] = {}
    for rel in rels_root.findall(f"{{{_NS_REL}}}Relationship"):
        rid = str(rel.get("Id") or "")
        rtype = str(rel.get("Type") or "")
        target = str(rel.get("Target") or "")
        if rid and target and str(rel.get("TargetMode") or "").lower() != "external":
            mapping[rid] = (rtype, _resolve_zip_target(part_path, target))
    return mapping


def _extract_color_from_node(
    node: ET.Element | None,
    clr_scheme: dict[str, str] | None = None,
    clr_map: dict[str, str] | None = None,
) -> str | None:
    if node is None:
        return None
    srgb = node.find(f"{{{_NS_A}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return "#" + _norm_hex(srgb.get("val"))
    sys_clr = node.find(f"{{{_NS_A}}}sysClr")
    if sys_clr is not None and sys_clr.get("lastClr"):
        return "#" + _norm_hex(sys_clr.get("lastClr"))
    scheme = node.find(f"{{{_NS_A}}}schemeClr")
    if scheme is not None and scheme.get("val") and clr_scheme:
        val = str(scheme.get("val"))
        mapped = (clr_map or {}).get(val, val)
        if mapped in clr_scheme:
            return clr_scheme[mapped]
        if val in clr_scheme:
            return clr_scheme[val]
    return None


def _extract_static_boxes(root: ET.Element | None, slide_w: float, slide_h: float) -> list[dict[str, Any]]:
    """提取母版或版式中非占位符静态装饰/LOGO/页眉页脚边界框（144 DPI 像素坐标）。"""
    if root is None or slide_w <= 0 or slide_h <= 0:
        return []
    boxes: list[dict[str, Any]] = []
    sp_tree = root.find(f".//{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
    if sp_tree is None:
        return boxes
    for child in list(sp_tree):
        local = child.tag.rsplit("}", 1)[-1]
        if local not in ("sp", "pic", "grpSp"):
            continue
        if child.find(f".//{{{_NS_P}}}nvPr/{{{_NS_P}}}ph") is not None:
            continue
        xfrm = child.find(f".//{{{_NS_A}}}xfrm")
        if xfrm is None:
            continue
        off = xfrm.find(f"{{{_NS_A}}}off")
        ext = xfrm.find(f"{{{_NS_A}}}ext")
        if off is None or ext is None:
            continue
        try:
            x = int(off.get("x", "0")) / EMU_PER_PX
            y = int(off.get("y", "0")) / EMU_PER_PX
            w = int(ext.get("cx", "0")) / EMU_PER_PX
            h = int(ext.get("cy", "0")) / EMU_PER_PX
        except ValueError:
            continue
        if w <= 2 or h <= 2:
            continue
        if (w * h) / (slide_w * slide_h) >= 0.72:
            continue
        c_nv = child.find(f".//{{{_NS_P}}}cNvPr")
        name = str(c_nv.get("name") or local) if c_nv is not None else local
        boxes.append({
            "name": name,
            "kind": local,
            "box_px": [round(x, 1), round(y, 1), round(w, 1), round(h, 1)],
        })
    return boxes


def _compute_safe_box(
    slide_w: float,
    slide_h: float,
    reserved_zones: list[dict[str, Any]],
) -> list[float]:
    """根据母版页眉/页脚/侧栏/浮标 LOGO 禁区推算正文内容安全区 [x, y, w, h]（144 DPI 像素）。"""
    pad_x = max(48.0, slide_w * 0.055)
    pad_top = max(48.0, slide_h * 0.065)
    pad_bottom = max(44.0, slide_h * 0.065)
    top_edge = pad_top
    bottom_edge = slide_h - pad_bottom
    left_edge = pad_x
    right_edge = slide_w - pad_x

    for zone in reserved_zones:
        x, y, w, h = zone["box_px"]
        x2, y2 = x + w, y + h
        # 顶栏/页眉/顶部横幅与角标（完全位于上 26% 内）
        if y2 <= slide_h * 0.26 and y < slide_h * 0.18:
            top_edge = max(top_edge, y2 + 18.0)
        # 底栏/页脚（位于下 22% 内）
        elif y >= slide_h * 0.78:
            bottom_edge = min(bottom_edge, y - 16.0)
        # 左侧装饰条或侧边浮标（宽 <= 22% 画布且贴左）
        elif w <= slide_w * 0.22 and x <= slide_w * 0.12:
            left_edge = max(left_edge, x2 + 18.0)
        # 右侧装饰条或侧边浮标（宽 <= 22% 画布且贴右）
        elif w <= slide_w * 0.22 and x2 >= slide_w * 0.84:
            right_edge = min(right_edge, x - 18.0)

    # 若双向挤压导致过窄，仅按比例钳制到单侧最大 28% 而不是丢弃避让
    if right_edge - left_edge < slide_w * 0.44:
        left_edge = min(left_edge, slide_w * 0.28)
        right_edge = max(right_edge, slide_w * 0.72)
    if bottom_edge - top_edge < slide_h * 0.44:
        top_edge = min(top_edge, slide_h * 0.28)
        bottom_edge = max(bottom_edge, slide_h * 0.72)

    return [
        round(left_edge, 1),
        round(top_edge, 1),
        round(right_edge - left_edge, 1),
        round(bottom_edge - top_edge, 1),
    ]


def _parse_theme_xml(t_root: ET.Element | None) -> tuple[str, dict[str, str], dict[str, str]]:
    clr_scheme: dict[str, str] = {}
    font_scheme = {"major_latin": "", "major_ea": "", "minor_latin": "", "minor_ea": ""}
    scheme_name = ""
    if t_root is None:
        return scheme_name, clr_scheme, font_scheme
    cs = t_root.find(f".//{{{_NS_A}}}clrScheme")
    if cs is not None:
        scheme_name = str(cs.get("name") or "")
        for slot in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"):
            col = _extract_color_from_node(cs.find(f"{{{_NS_A}}}{slot}"))
            if col:
                clr_scheme[slot] = col
    fs = t_root.find(f".//{{{_NS_A}}}fontScheme")
    if fs is not None:
        for key, tag in (("major", "majorFont"), ("minor", "minorFont")):
            fn = fs.find(f"{{{_NS_A}}}{tag}")
            if fn is None:
                continue
            lat = fn.find(f"{{{_NS_A}}}latin")
            if lat is not None and lat.get("typeface"):
                font_scheme[f"{key}_latin"] = str(lat.get("typeface"))
            ea = fn.find(f"{{{_NS_A}}}ea")
            ea_face = str(ea.get("typeface") or "") if ea is not None else ""
            if not ea_face:
                for sc in fn.findall(f"{{{_NS_A}}}font"):
                    if sc.get("script") in ("Hans", "Hant") and sc.get("typeface"):
                        ea_face = str(sc.get("typeface"))
                        break
            font_scheme[f"{key}_ea"] = ea_face
    return scheme_name, clr_scheme, font_scheme


def _infer_layout_role(lname: str, ph_types: list[str], is_blank_like: bool) -> str:
    """按版式名称与占位符类型推断语义角色（cover / section / finale / blank / content）。"""
    low = str(lname or "").strip().lower()
    if any(k in low for k in ("封底", "尾页", "致谢", "结束", "ending", "closing", "finale", "thank", "back cover")):
        return "finale"
    if any(k in low for k in ("封面", "主标题", "title slide", "cover")) or ("ctrTitle" in ph_types):
        return "cover"
    if any(k in low for k in ("章节", "过渡", "目录", "节标题", "section", "divider", "chapter", "agenda")):
        return "section"
    if is_blank_like or any(k in low for k in ("空白", "blank")):
        return "blank"
    return "content"


def inspect_template_master(template_path: Path | str) -> dict[str, Any]:
    """只读解析任意官方 .pptx 的主题色、字体、版式顺序、禁区与 144 DPI 内容安全区（纯标准库）。"""
    path = Path(template_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"模板文件不存在：{path}")
    if path.stat().st_size == 0 or not zipfile.is_zipfile(path):
        raise ValueError(f"不是有效的 PPTX（ZIP）文件：{path}")

    budget = _SafeZipBudget()
    with zipfile.ZipFile(path, "r") as zf:
        pres_root = budget.read_xml(zf, "ppt/presentation.xml")
        if pres_root is None:
            raise ValueError(f"模板缺少 ppt/presentation.xml：{path}")

        sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
        cx = int(sld_sz.get("cx", "12192000")) if sld_sz is not None else 12192000
        cy = int(sld_sz.get("cy", "6858000")) if sld_sz is not None else 6858000
        if cx <= 0 or cy <= 0:
            raise ValueError(f"模板画布尺寸非法：{cx}x{cy}")
        canvas_w = round(cx / EMU_PER_PX, 1)
        canvas_h = round(cy / EMU_PER_PX, 1)

        # 1. 通过 presentation.xml + .rels 解析主 slideMaster（而非文件名盲猜）
        pres_rels = _load_rels(zf, budget, "ppt/presentation.xml")
        master_part: str | None = None
        master_id_el = pres_root.find(f"{{{_NS_P}}}sldMasterIdLst/{{{_NS_P}}}sldMasterId")
        if master_id_el is not None:
            rid = master_id_el.get(f"{{{_NS_R}}}id") or ""
            if rid in pres_rels:
                master_part = pres_rels[rid][1]
        if master_part is None:
            for rtype, target in pres_rels.values():
                if rtype == _MASTER_REL_TYPE:
                    master_part = target
                    break
        if master_part is None:
            cands = sorted(
                (m for m in zf.namelist() if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", m)),
                key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
            )
            master_part = cands[0] if cands else None

        master_root: ET.Element | None = None
        master_rels: dict[str, tuple[str, str]] = {}
        if master_part:
            master_root = budget.read_xml(zf, master_part)
            master_rels = _load_rels(zf, budget, master_part)

        # 2. 沿主母版 .rels 查找真实关联的 theme*.xml（回退 presentation .rels 再按数字序）
        theme_part: str | None = None
        for rtype, target in master_rels.values():
            if rtype == _THEME_REL_TYPE:
                theme_part = target
                break
        if theme_part is None:
            for rtype, target in pres_rels.values():
                if rtype == _THEME_REL_TYPE:
                    theme_part = target
                    break
        if theme_part is None:
            tcands = sorted(
                (m for m in zf.namelist() if re.match(r"^ppt/theme/theme\d+\.xml$", m)),
                key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
            )
            theme_part = tcands[0] if tcands else None

        scheme_name, clr_scheme, font_scheme = _parse_theme_xml(
            budget.read_xml(zf, theme_part) if theme_part else None
        )

        # 3. 提取主母版 clrMap、真实背景色（含 srgbClr / schemeClr / bgRef）与静态禁区
        clr_map: dict[str, str] = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        reserved_zones: list[dict[str, Any]] = []
        master_bg_hex: str | None = None
        if master_root is not None:
            cm_el = master_root.find(f"{{{_NS_P}}}clrMap")
            if cm_el is not None:
                for k, v in cm_el.attrib.items():
                    clr_map[k] = v
            reserved_zones.extend(_extract_static_boxes(master_root, canvas_w, canvas_h))
            bg_node = master_root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}bg")
            if bg_node is not None:
                solid_fill = bg_node.find(f"{{{_NS_P}}}bgPr/{{{_NS_A}}}solidFill")
                if solid_fill is not None:
                    master_bg_hex = _extract_color_from_node(solid_fill, clr_scheme, clr_map)
                if master_bg_hex is None:
                    bg_ref = bg_node.find(f"{{{_NS_P}}}bgRef")
                    if bg_ref is not None:
                        master_bg_hex = _extract_color_from_node(bg_ref, clr_scheme, clr_map)

        # 4. 严格按主母版 p:sldLayoutIdLst 顺序枚举版式，确保 index 与 python-pptx prs.slide_layouts[idx] 1:1 对齐
        ordered_layout_parts: list[str] = []
        if master_root is not None:
            for lid in master_root.findall(f"{{{_NS_P}}}sldLayoutIdLst/{{{_NS_P}}}sldLayoutId"):
                rid = lid.get(f"{{{_NS_R}}}id") or ""
                if rid in master_rels and master_rels[rid][0] == _LAYOUT_REL_TYPE:
                    ordered_layout_parts.append(master_rels[rid][1])
        if not ordered_layout_parts:
            ordered_layout_parts = sorted(
                (m for m in zf.namelist() if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", m)),
                key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
            )

        layouts: list[dict[str, Any]] = []
        layout_roles: dict[str, int] = {}
        for idx, lm in enumerate(ordered_layout_parts):
            l_root = budget.read_xml(zf, lm)
            if l_root is None:
                continue
            c_sld = l_root.find(f"{{{_NS_P}}}cSld")
            lname = str(c_sld.get("name") or f"Layout {idx + 1}") if c_sld is not None else f"Layout {idx + 1}"
            phs = l_root.findall(f".//{{{_NS_P}}}nvPr/{{{_NS_P}}}ph")
            ph_types = [str(p.get("type") or "body") for p in phs]
            non_meta_phs = [t for t in ph_types if t not in ("dt", "ftr", "sldNum")]
            is_blank_like = len(non_meta_phs) == 0 or ("blank" in lname.lower()) or ("空白" in lname)
            role = _infer_layout_role(lname, ph_types, is_blank_like)
            lay_static_zones = _extract_static_boxes(l_root, canvas_w, canvas_h)
            combined_zones = list(reserved_zones) + lay_static_zones
            lay_safe_box = _compute_safe_box(canvas_w, canvas_h, combined_zones)
            layouts.append({
                "index": idx,
                "part": lm,
                "name": lname,
                "role": role,
                "placeholder_count": len(phs),
                "content_placeholder_count": len(non_meta_phs),
                "is_blank_like": is_blank_like,
                "reserved_zones": combined_zones,
                "safe_box_px": lay_safe_box,
            })
            # 每个语义角色优先记录最干净（非元数据占位符最少）的版式索引
            if role not in layout_roles:
                layout_roles[role] = idx
            else:
                prev_meta = layouts[layout_roles[role]]
                if len(non_meta_phs) < int(prev_meta["content_placeholder_count"]):
                    layout_roles[role] = idx

    bg1_slot = clr_map.get("bg1", "lt1")
    tx1_slot = clr_map.get("tx1", "dk1")
    bg_hex = master_bg_hex or clr_scheme.get(bg1_slot) or clr_scheme.get("lt1") or "#F6F2EA"
    polarity = "dark" if _hex_luma(bg_hex) < 0.38 else "light"
    ink_hex = (
        clr_scheme.get(tx1_slot)
        or (clr_scheme.get("lt1") if polarity == "dark" else clr_scheme.get("dk1"))
        or ("#F3EFE7" if polarity == "dark" else "#1D1916")
    )
    accent_hex = clr_scheme.get("accent1") or "#B84A27"
    safe_box_px = _compute_safe_box(canvas_w, canvas_h, reserved_zones)

    theme_json = {
        "polarity": polarity,
        "bg": bg_hex,
        "ink": ink_hex,
        "accent": accent_hex,
        "font_style": "editorial-tech",
        "template_source": path.name,
        "clr_scheme": clr_scheme,
        "font_scheme": font_scheme,
        "safe_box_px": safe_box_px,
    }
    return {
        "ok": True,
        "template": str(path),
        "scheme_name": scheme_name,
        "canvas_emu": [cx, cy],
        "canvas_px": [canvas_w, canvas_h],
        "polarity": polarity,
        "clr_scheme": clr_scheme,
        "font_scheme": font_scheme,
        "layouts": layouts,
        "layout_roles": layout_roles,
        "reserved_zones": reserved_zones,
        "safe_box_px": safe_box_px,
        "theme_json": theme_json,
    }


def build_theme_color_lookup(clr_scheme: dict[str, str] | None) -> dict[str, str]:
    """构建大写 6 位 HEX -> OOXML 主题色槽名反向查找表。"""
    if not isinstance(clr_scheme, dict):
        return {}
    order = ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "dk1", "lt1", "dk2", "lt2", "hlink", "folHlink")
    lookup: dict[str, str] = {}
    for slot in order:
        raw = clr_scheme.get(slot)
        if not raw:
            continue
        hx = _norm_hex(raw, "")
        if hx and hx not in lookup:
            lookup[hx] = slot
    return lookup


def apply_scheme_or_rgb(fill_or_font_color: Any, hex_str: str, theme_lookup: dict[str, str] | None = None) -> str:
    """若目标颜色命中主题色槽则通过 python-pptx 官方 API 绑定 schemeClr，否则写精确 sRGB；返回绑定模式。"""
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_THEME_COLOR

    slot_to_mso = {
        "dk1": MSO_THEME_COLOR.DARK_1,
        "lt1": MSO_THEME_COLOR.LIGHT_1,
        "dk2": MSO_THEME_COLOR.DARK_2,
        "lt2": MSO_THEME_COLOR.LIGHT_2,
        "accent1": MSO_THEME_COLOR.ACCENT_1,
        "accent2": MSO_THEME_COLOR.ACCENT_2,
        "accent3": MSO_THEME_COLOR.ACCENT_3,
        "accent4": MSO_THEME_COLOR.ACCENT_4,
        "accent5": MSO_THEME_COLOR.ACCENT_5,
        "accent6": MSO_THEME_COLOR.ACCENT_6,
        "hlink": MSO_THEME_COLOR.HYPERLINK,
        "folHlink": MSO_THEME_COLOR.FOLLOWED_HYPERLINK,
    }
    hx = _norm_hex(hex_str)
    slot = (theme_lookup or {}).get(hx)
    if slot and slot in slot_to_mso:
        fill_or_font_color.theme_color = slot_to_mso[slot]
        return f"scheme:{slot}"
    fill_or_font_color.rgb = RGBColor.from_string(hx)
    return f"rgb:{hx}"


def build_clr_scheme_from_palette(palette: dict[str, Any]) -> dict[str, str]:
    """将 palette.py 生成的 OKLCH 调色板映射为规范 12 槽 OOXML clrScheme。"""
    surfaces = palette.get("surfaces") or {}
    semantic = palette.get("semantic") or {}
    neutral = palette.get("neutral_scale") or {}
    series = list(palette.get("chart_series") or ())
    is_dark = str(palette.get("polarity") or "dark").lower() == "dark"

    dk1 = _norm_hex(neutral.get("950") if is_dark else semantic.get("text_primary"), "1D1916")
    lt1 = _norm_hex(semantic.get("text_primary") if is_dark else surfaces.get("surface_1"), "F6F2EA")
    dk2 = _norm_hex(surfaces.get("surface_2") if is_dark else neutral.get("800"), "262320")
    lt2 = _norm_hex(surfaces.get("surface_3") if is_dark else surfaces.get("surface_3"), "EAE5DC")

    acc_fallbacks = [
        _norm_hex(semantic.get("accent_fill") or palette.get("accent"), "B84A27"),
        _norm_hex(palette.get("muted_series"), "7A7671"),
        "1F5E51",
        "234B8E",
        "8F2636",
        "6D5A38",
    ]
    accents: list[str] = []
    for idx in range(6):
        cand = series[idx] if idx < len(series) else acc_fallbacks[idx]
        accents.append(_norm_hex(cand, acc_fallbacks[idx]))

    return {
        "dk1": f"#{dk1}",
        "lt1": f"#{lt1}",
        "dk2": f"#{dk2}",
        "lt2": f"#{lt2}",
        "accent1": f"#{accents[0]}",
        "accent2": f"#{accents[1]}",
        "accent3": f"#{accents[2]}",
        "accent4": f"#{accents[3]}",
        "accent5": f"#{accents[4]}",
        "accent6": f"#{accents[5]}",
        "hlink": f"#{_norm_hex(semantic.get('accent_text'), accents[0])}",
        "folHlink": f"#{_norm_hex(palette.get('muted_series'), accents[1])}",
    }


def _upsert_font_collection_ordered(fn_el: Any, a_ns: str, latin_font: str, ea_font: str) -> None:
    """严格按 ECMA-376 CT_FontCollection 顺序维护子元素：latin -> ea -> cs -> font -> extLst。"""
    from lxml import etree

    latin_el = fn_el.find(f"{a_ns}latin")
    if latin_el is None:
        latin_el = etree.Element(f"{a_ns}latin")
        fn_el.insert(0, latin_el)
    latin_el.set("typeface", latin_font)

    ea_el = fn_el.find(f"{a_ns}ea")
    if ea_el is None:
        ea_el = etree.Element(f"{a_ns}ea")
        idx = list(fn_el).index(latin_el) + 1
        fn_el.insert(idx, ea_el)
    ea_el.set("typeface", ea_font)

    cs_el = fn_el.find(f"{a_ns}cs")
    if cs_el is None:
        cs_el = etree.Element(f"{a_ns}cs")
        idx = list(fn_el).index(ea_el) + 1
        fn_el.insert(idx, cs_el)
        cs_el.set("typeface", "")

    hans_el = None
    for sc in fn_el.findall(f"{a_ns}font"):
        if sc.get("script") == "Hans":
            hans_el = sc
            break
    if hans_el is None:
        hans_el = etree.Element(f"{a_ns}font")
        hans_el.set("script", "Hans")
        ext_el = fn_el.find(f"{a_ns}extLst")
        if ext_el is not None:
            fn_el.insert(list(fn_el).index(ext_el), hans_el)
        else:
            fn_el.append(hans_el)
    hans_el.set("typeface", ea_font)


def apply_ooxml_theme(
    prs: Any,
    palette: dict[str, Any],
    *,
    latin_font: str = "Segoe UI",
    ea_font: str = "Microsoft YaHei",
    scheme_name: str = "yf-ppt-v3",
) -> dict[str, Any]:
    """向 Presentation 的 ppt/theme/theme1.xml 写入规范 clrScheme 与符合 XSD 顺序的 fontScheme。"""
    from lxml import etree

    clr_scheme = build_clr_scheme_from_palette(palette)
    if not prs.slide_masters:
        return {"ok": False, "reason": "no_slide_master", "clr_scheme": clr_scheme}

    master = prs.slide_masters[0]
    theme_part = None
    for rel in master.part.rels.values():
        if rel.reltype == _THEME_REL_TYPE:
            theme_part = rel.target_part
            break
    if theme_part is None:
        return {"ok": False, "reason": "no_theme_part", "clr_scheme": clr_scheme}

    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    root = etree.fromstring(theme_part.blob, parser=parser)
    a_ns = f"{{{_NS_A}}}"
    theme_el = root.find(f"{a_ns}themeElements")
    if theme_el is None:
        return {"ok": False, "reason": "no_theme_elements", "clr_scheme": clr_scheme}

    cs = theme_el.find(f"{a_ns}clrScheme")
    if cs is None:
        cs = etree.SubElement(theme_el, f"{a_ns}clrScheme")
    cs.set("name", scheme_name)
    for slot in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"):
        slot_el = cs.find(f"{a_ns}{slot}")
        if slot_el is None:
            slot_el = etree.SubElement(cs, f"{a_ns}{slot}")
        else:
            for ch in list(slot_el):
                slot_el.remove(ch)
        srgb = etree.SubElement(slot_el, f"{a_ns}srgbClr")
        srgb.set("val", _norm_hex(clr_scheme[slot]))

    fs = theme_el.find(f"{a_ns}fontScheme")
    if fs is None:
        fs = etree.SubElement(theme_el, f"{a_ns}fontScheme")
    fs.set("name", scheme_name)
    for tag in ("majorFont", "minorFont"):
        fn = fs.find(f"{a_ns}{tag}")
        if fn is None:
            fn = etree.SubElement(fs, f"{a_ns}{tag}")
        _upsert_font_collection_ordered(fn, a_ns, latin_font, ea_font)

    theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return {
        "ok": True,
        "scheme_name": scheme_name,
        "clr_scheme": clr_scheme,
        "fonts": {"latin": latin_font, "ea": ea_font},
    }


def open_template_presentation(
    template_path: Path | str,
    *,
    layout_hint: str | None = None,
    drop_existing_slides: bool = True,
) -> tuple[Any, Any, dict[str, Any]]:
    """加载官方 .pptx 模板并选出保留母版 LOGO/页眉/页脚/主题色的目标版式。"""
    from pptx import Presentation

    info = inspect_template_master(template_path)
    prs = Presentation(str(Path(template_path).resolve()))
    if not prs.slide_layouts:
        raise ValueError(f"模板缺少可用 slideLayout：{template_path}")

    chosen_layout = None
    hint_low = str(layout_hint or "").strip().lower()
    if hint_low:
        for lay in prs.slide_layouts:
            if hint_low in str(getattr(lay, "name", "") or "").lower():
                chosen_layout = lay
                break
    if chosen_layout is None:
        best_idx = 0
        best_score = (999, 999)
        for meta_lay in info["layouts"]:
            idx = int(meta_lay["index"])
            if idx >= len(prs.slide_layouts):
                continue
            score = (0 if meta_lay["is_blank_like"] else 1, int(meta_lay["content_placeholder_count"]))
            if score < best_score:
                best_score = score
                best_idx = idx
        chosen_layout = prs.slide_layouts[best_idx]

    if drop_existing_slides:
        sld_id_lst = prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            r_id = sld_id.get(f"{{{_NS_R}}}id")
            if r_id:
                try:
                    prs.part.drop_rel(r_id)
                except KeyError:
                    pass
            sld_id_lst.remove(sld_id)
        # 同步清理 p:custShowLst 防止悬空幻灯片 ID 引用导致 PowerPoint 修复弹窗
        cust_show_lst = prs._element.find(f"{{{_NS_P}}}custShowLst")
        if cust_show_lst is not None:
            prs._element.remove(cust_show_lst)

    info["selected_layout"] = str(getattr(chosen_layout, "name", "") or "")
    return prs, chosen_layout, info


def resolve_slide_layout(
    prs: Any,
    template_info: dict[str, Any] | None,
    *,
    page: int,
    total: int,
    slide_layout_hint: str | None = None,
    slide_role: str | None = None,
    default_layout: Any = None,
    explicit_global_layout: bool = False,
) -> Any:
    """为官方模板中的单页智能路由对应版式（显式页级 layout > 页级 role > 首末页启发 > 默认空白版式）。"""
    layouts = list(getattr(prs, "slide_layouts", []) or [])
    if not layouts:
        return default_layout
    fallback = default_layout if default_layout is not None else layouts[0]

    # 1. 页级显式 layout 名称关键词优先
    hint = str(slide_layout_hint or "").strip().lower()
    if hint:
        for lay in layouts:
            if hint in str(getattr(lay, "name", "") or "").lower():
                return lay

    # 2. 若调用方显式指定了全局 --template-layout 且本页未单独覆盖，则严格尊重全局设定
    if explicit_global_layout and not slide_role:
        return fallback

    roles_map = (template_info or {}).get("layout_roles") or {}
    if not isinstance(roles_map, dict) or not roles_map:
        return fallback

    # 3. 按语义角色路由（显式 slide_role 精确路由任意对应母版；无显式角色时仅自动匹配干净无占位符的对应母版，避免露出空占位虚线框）
    role = str(slide_role or "").strip().lower()
    explicit_role = bool(role)
    if role in ("divider", "chapter"):
        role = "section"
    elif role in ("ending", "closing"):
        role = "finale"
    if not role:
        if page == 1 and "cover" in roles_map:
            role = "cover"
        elif total >= 3 and page == total and "finale" in roles_map:
            role = "finale"
        elif "blank" in roles_map:
            role = "blank"
        elif "content" in roles_map:
            role = "content"

    if role in roles_map:
        idx = int(roles_map[role])
        if 0 <= idx < len(layouts):
            if explicit_role:
                return layouts[idx]
            layouts_meta = (template_info or {}).get("layouts") or []
            lay_meta = layouts_meta[idx] if idx < len(layouts_meta) else {}
            if lay_meta.get("is_blank_like") or int(lay_meta.get("content_placeholder_count", 1)) == 0:
                return layouts[idx]
    return fallback
