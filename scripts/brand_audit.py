#!/usr/bin/env python3
"""yf-ppt v4.7.0 企业品牌规范 JSON 自动审计器（100% 纯标准库，完整兼容 `python -S`）。

零第三方依赖直读 `.pptx` OOXML，按声明式 `brand-spec.json` 自动核验 4 轴企业合规：
1. 授权字体白名单（解析 `<a:latin>`/`<a:ea>`/`<a:cs>` 与 `theme1.xml` 主题继承字体）；
2. 品牌色板容差（纯标准库 sRGB → D65 XYZ → CIELAB ΔE76，支持低彩度中性色放行并推荐最近品牌色）；
3. LOGO 保留禁区与页面安全边距（统一 144 DPI 6350 EMU/px，自动豁免全幅底板与 LOGO 自身形状）；
4. 正文与页脚最小字号红线（默认正文 >= 14pt、页脚 >= 11pt）。
"""
from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path
import re
import sys
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

SCHEMA_VERSION = "yf-brand-audit/v1"
EMU_PER_PX = 6350.0
MAX_SINGLE_ENTRY_BYTES = 8 * 1024 * 1024
MAX_TOTAL_UNCOMPRESSED_BYTES = 32 * 1024 * 1024
MAX_COMPRESSION_RATIO = 100.0
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_LOGO_NAME_RE = re.compile(r"(logo|brand|watermark|badge|emblem|徽标|标志|商标)", re.IGNORECASE)

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _clean_text(raw: Any) -> str:
    return _XML_ILLEGAL_RE.sub("", str(raw if raw is not None else "")).strip()


def _norm_hex(raw: Any) -> str | None:
    s = str(raw or "").strip().lstrip("#").upper()
    if len(s) == 6 and all(c in "0123456789ABCDEF" for c in s):
        return s
    return None


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _rgb_to_lab(r: int, g: int, b: int) -> tuple[float, float, float]:
    """纯标准库 sRGB → D65 XYZ → CIE L*a*b*。"""
    def _lin(c: int) -> float:
        s = c / 255.0
        return s / 12.92 if s <= 0.04045 else ((s + 0.055) / 1.055) ** 2.4

    rl, gl, bl = _lin(r), _lin(g), _lin(b)
    x = (rl * 0.4124564 + gl * 0.3575761 + bl * 0.1804375) / 0.95047
    y = (rl * 0.2126729 + gl * 0.7151522 + bl * 0.0721750) / 1.00000
    z = (rl * 0.0193339 + gl * 0.1191920 + bl * 0.9503041) / 1.08883

    def _f(t: float) -> float:
        return t ** (1.0 / 3.0) if t > 0.008856 else (7.787 * t) + (16.0 / 116.0)

    fx, fy, fz = _f(x), _f(y), _f(z)
    return 116.0 * fy - 16.0, 500.0 * (fx - fy), 200.0 * (fy - fz)


def _delta_e76(hex_a: str, hex_b: str) -> float:
    la, aa, ba = _rgb_to_lab(*_hex_to_rgb(hex_a))
    lb, ab, bb = _rgb_to_lab(*_hex_to_rgb(hex_b))
    return math.sqrt((la - lb) ** 2 + (aa - ab) ** 2 + (ba - bb) ** 2)


def _chroma(hex_c: str) -> float:
    _, a, b = _rgb_to_lab(*_hex_to_rgb(hex_c))
    return math.sqrt(a * a + b * b)


def _safe_parse_xml(raw: bytes, label: str) -> ET.Element:
    upper = raw[:4096].upper()
    if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper:
        raise ValueError(f"检测到不安全的 XML 声明（防 XXE）：{label}")
    if b"<!DOCTYPE" in raw.upper() or b"<!ENTITY" in raw.upper():
        raise ValueError(f"检测到不安全的 XML 声明（防 XXE）：{label}")
    text = _XML_ILLEGAL_RE.sub("", raw.decode("utf-8", errors="replace"))
    return ET.fromstring(text)


def _check_pptx_zip_budget(zf: zipfile.ZipFile) -> None:
    total = 0
    for info in zf.infolist():
        if info.file_size > MAX_SINGLE_ENTRY_BYTES:
            raise ValueError(f"PPTX 成员 {info.filename} 超过单条目解压预算（>{MAX_SINGLE_ENTRY_BYTES} B）。")
        total += info.file_size
        if total > MAX_TOTAL_UNCOMPRESSED_BYTES:
            raise ValueError(f"PPTX 解压总量超过安全预算（>{MAX_TOTAL_UNCOMPRESSED_BYTES} B）。")
        if info.compress_size > 0 and (info.file_size / info.compress_size) > MAX_COMPRESSION_RATIO:
            raise ValueError(f"PPTX 成员 {info.filename} 压缩比异常（>{MAX_COMPRESSION_RATIO:.0f}x）。")


def _read_theme_fonts(zf: zipfile.ZipFile) -> dict[str, str]:
    """从 ppt/theme/theme1.xml 读取主题大小字体以解析 +mj-ea / +mn-lt 继承字族。"""
    mapping: dict[str, str] = {}
    if "ppt/theme/theme1.xml" not in zf.namelist():
        return mapping
    root = _safe_parse_xml(zf.read("ppt/theme/theme1.xml"), "ppt/theme/theme1.xml")
    font_scheme = root.find(f".//{{{_NS_A}}}fontScheme")
    if font_scheme is None:
        return mapping
    for prefix, tag in (("mj", "majorFont"), ("mn", "minorFont")):
        blk = font_scheme.find(f"{{{_NS_A}}}{tag}")
        if blk is None:
            continue
        for sub_tag, code in (("latin", "lt"), ("ea", "ea"), ("cs", "cs")):
            el = blk.find(f"{{{_NS_A}}}{sub_tag}")
            tf = _clean_text(el.attrib.get("typeface")) if el is not None else ""
            if tf:
                mapping[f"+{prefix}-{code}"] = tf
    return mapping


def _ordered_slide_paths(zf: zipfile.ZipFile) -> tuple[list[str], float, float]:
    """沿 presentation.xml 的 <p:sldIdLst> 与 rels 返回真实放映顺序页路径与画布像素宽高。"""
    if "ppt/presentation.xml" not in zf.namelist():
        raise ValueError("无效的 PPTX 文件：缺少 ppt/presentation.xml。")
    pres_root = _safe_parse_xml(zf.read("ppt/presentation.xml"), "ppt/presentation.xml")

    cx, cy = 12192000.0, 6858000.0
    sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
    if sld_sz is not None:
        try:
            c_x = float(sld_sz.attrib.get("cx") or 0)
            c_y = float(sld_sz.attrib.get("cy") or 0)
            if c_x > 0 and c_y > 0:
                cx, cy = c_x, c_y
        except ValueError:
            pass
    canvas_w = round(cx / EMU_PER_PX, 2)
    canvas_h = round(cy / EMU_PER_PX, 2)

    rels_map: dict[str, str] = {}
    rels_path = "ppt/_rels/presentation.xml.rels"
    if rels_path in zf.namelist():
        rels_root = _safe_parse_xml(zf.read(rels_path), rels_path)
        for rel in rels_root:
            rid = rel.attrib.get("Id") or ""
            target = (rel.attrib.get("Target") or "").lstrip("/")
            if rid and target:
                if not target.startswith("ppt/"):
                    target = "ppt/" + target
                rels_map[rid] = target

    slide_paths: list[str] = []
    sld_id_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_id_lst is not None:
        for sld_id in sld_id_lst.findall(f"{{{_NS_P}}}sldId"):
            rid = sld_id.attrib.get(f"{{{_NS_R}}}id") or ""
            target = rels_map.get(rid)
            if target and target in zf.namelist():
                slide_paths.append(target)

    return slide_paths, canvas_w, canvas_h


def _normalize_brand_spec(spec: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(spec, dict):
        raise ValueError("brand-spec 必须为 JSON 对象。")

    allowed_fonts: list[str] = []
    for f in spec.get("allowed_fonts") or ():
        clean = _clean_text(f)
        if clean:
            allowed_fonts.append(clean)

    brand_colors: list[str] = []
    for c in spec.get("brand_colors") or ():
        nh = _norm_hex(c)
        if nh and nh not in brand_colors:
            brand_colors.append(nh)

    max_delta_e = float(spec.get("max_delta_e", 12.0))
    if not math.isfinite(max_delta_e) or max_delta_e < 0.0:
        raise ValueError("max_delta_e 必须为非负有限数字。")

    allow_neutrals = bool(spec.get("allow_neutrals", True))
    neutral_chroma_max = float(spec.get("neutral_chroma_max", 7.0))

    raw_margin = spec.get("safe_margin_px")
    margins = {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}
    if isinstance(raw_margin, (int, float)) and not isinstance(raw_margin, bool):
        m = max(0.0, float(raw_margin))
        margins = {"left": m, "right": m, "top": m, "bottom": m}
    elif isinstance(raw_margin, dict):
        for k in ("left", "right", "top", "bottom"):
            if k in raw_margin and raw_margin[k] is not None:
                margins[k] = max(0.0, float(raw_margin[k]))

    logo_zones: list[tuple[float, float, float, float]] = []
    for idx, z in enumerate(spec.get("logo_zones") or ()):
        if isinstance(z, (list, tuple)) and len(z) == 4:
            zx, zy, zw, zh = (float(v) for v in z)
            if zw > 0 and zh > 0:
                logo_zones.append((zx, zy, zw, zh))
        elif isinstance(z, dict):
            zx = float(z.get("x", 0.0))
            zy = float(z.get("y", 0.0))
            zw = float(z.get("w", 0.0))
            zh = float(z.get("h", 0.0))
            if zw > 0 and zh > 0:
                logo_zones.append((zx, zy, zw, zh))
        else:
            raise ValueError(f"logo_zones[{idx}] 须为 [x, y, w, h] 或 {{x,y,w,h}} 对象。")

    min_body_pt = float(spec.get("min_body_pt", 14.0))
    min_footer_pt = float(spec.get("min_footer_pt", 11.0))

    return {
        "brand_name": _clean_text(spec.get("brand_name") or "Brand Spec"),
        "allowed_fonts": allowed_fonts,
        "allowed_fonts_lower": {f.lower() for f in allowed_fonts},
        "brand_colors": brand_colors,
        "max_delta_e": max_delta_e,
        "allow_neutrals": allow_neutrals,
        "neutral_chroma_max": max(0.0, neutral_chroma_max),
        "safe_margin_px": margins,
        "logo_zones": logo_zones,
        "min_body_pt": max(6.0, min_body_pt),
        "min_footer_pt": max(6.0, min_footer_pt),
    }


def _rect_intersects(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    ax0, ay0, aw, ah = a
    bx0, by0, bw, bh = b
    ax1, ay1 = ax0 + aw, ay0 + ah
    bx1, by1 = bx0 + bw, by0 + bh
    ix0, iy0 = max(ax0, bx0), max(ay0, by0)
    ix1, iy1 = min(ax1, bx1), min(ay1, by1)
    # 超过 4px 的真实交叠才视为侵入，忽略 1–2px 描边贴齐
    return (ix1 - ix0) > 4.0 and (iy1 - iy0) > 4.0


def _shape_bbox_px(elem: ET.Element) -> tuple[float, float, float, float] | None:
    xfrm = elem.find(f"{{{_NS_P}}}spPr/{{{_NS_A}}}xfrm")
    if xfrm is None:
        xfrm = elem.find(f"{{{_NS_P}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{_NS_A}}}off")
    ext = xfrm.find(f"{{{_NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        x = float(off.attrib.get("x") or 0) / EMU_PER_PX
        y = float(off.attrib.get("y") or 0) / EMU_PER_PX
        w = float(ext.attrib.get("cx") or 0) / EMU_PER_PX
        h = float(ext.attrib.get("cy") or 0) / EMU_PER_PX
        if w <= 0 or h <= 0:
            return None
        return x, y, w, h
    except ValueError:
        return None


def _shape_name(elem: ET.Element) -> str:
    for path in (
        f"{{{_NS_P}}}nvSpPr/{{{_NS_P}}}cNvPr",
        f"{{{_NS_P}}}nvPicPr/{{{_NS_P}}}cNvPr",
        f"{{{_NS_P}}}nvGraphicFramePr/{{{_NS_P}}}cNvPr",
    ):
        el = elem.find(path)
        if el is not None:
            return _clean_text(el.attrib.get("name"))
    return ""


def audit_pptx_brand(
    pptx_path: Path | str,
    brand_spec: dict[str, Any] | Path | str,
) -> dict[str, Any]:
    """按企业品牌规范审计目标 `.pptx`，返回完整结构化合规报告。"""
    deck_file = Path(pptx_path)
    if not deck_file.is_file():
        raise FileNotFoundError(f"待审计 PPTX 不存在：{deck_file}")

    if isinstance(brand_spec, (str, Path)):
        spec_raw = json.loads(Path(brand_spec).read_text(encoding="utf-8-sig"))
    else:
        spec_raw = brand_spec
    cfg = _normalize_brand_spec(spec_raw)

    violations: list[dict[str, Any]] = []
    rule_counts: dict[str, int] = {
        "unauthorized_font": 0,
        "off_brand_color": 0,
        "logo_zone_intrusion": 0,
        "safe_margin_overflow": 0,
        "font_size_below_min": 0,
    }

    with zipfile.ZipFile(deck_file, "r") as zf:
        _check_pptx_zip_budget(zf)
        theme_fonts = _read_theme_fonts(zf)
        slide_paths, canvas_w, canvas_h = _ordered_slide_paths(zf)
        canvas_area = max(1.0, canvas_w * canvas_h)

        visible_idx = 0
        for s_path in slide_paths:
            root = _safe_parse_xml(zf.read(s_path), s_path)
            if root.attrib.get("show") == "0":
                continue
            visible_idx += 1
            seen_fonts_on_slide: set[str] = set()
            seen_colors_on_slide: set[str] = set()

            sp_tree = root.find(f"{{{_NS_P}}}cSld/{{{_NS_P}}}spTree")
            if sp_tree is None:
                continue

            for elem in list(sp_tree):
                tag = elem.tag.split("}", 1)[-1] if "}" in elem.tag else elem.tag
                if tag not in ("sp", "pic", "graphicFrame"):
                    continue

                sname = _shape_name(elem)
                bbox = _shape_bbox_px(elem)
                texts = ["".join(t.itertext()).strip() for t in elem.findall(f".//{{{_NS_A}}}t")]
                combined_text = " ".join(t for t in texts if t).strip()
                is_logo_shape = bool(_LOGO_NAME_RE.search(sname))
                is_bg_backdrop = (
                    bbox is not None
                    and not combined_text
                    and ((bbox[2] * bbox[3]) / canvas_area) >= 0.85
                )

                # 1) 禁区与安全边距审计
                if bbox is not None and not is_bg_backdrop:
                    bx, by, bw, bh = bbox
                    if not is_logo_shape and cfg["logo_zones"]:
                        for z_idx, lz in enumerate(cfg["logo_zones"]):
                            if _rect_intersects(bbox, lz):
                                rule_counts["logo_zone_intrusion"] += 1
                                violations.append({
                                    "slide": visible_idx,
                                    "rule": "logo_zone_intrusion",
                                    "severity": "error",
                                    "shape": sname or tag,
                                    "detail": f"元素（{bx:.0f},{by:.0f},{bw:.0f}x{bh:.0f}）侵入第 {z_idx + 1} 号 LOGO 保留禁区 {list(lz)}。",
                                    "suggestion": "将正文或图表移出 LOGO 禁区，保持至少 16px 呼吸间距。",
                                })
                                break

                    m = cfg["safe_margin_px"]
                    if combined_text and not is_logo_shape and any(v > 0 for v in m.values()):
                        overflows: list[str] = []
                        if m["left"] > 0 and bx < m["left"] - 2.0:
                            overflows.append(f"左越界({bx:.0f}<{m['left']:.0f})")
                        if m["right"] > 0 and (bx + bw) > (canvas_w - m["right"] + 2.0):
                            overflows.append(f"右越界({bx + bw:.0f}>{canvas_w - m['right']:.0f})")
                        if m["top"] > 0 and by < m["top"] - 2.0:
                            overflows.append(f"上越界({by:.0f}<{m['top']:.0f})")
                        if m["bottom"] > 0 and (by + bh) > (canvas_h - m["bottom"] + 2.0):
                            overflows.append(f"下越界({by + bh:.0f}>{canvas_h - m['bottom']:.0f})")
                        if overflows:
                            rule_counts["safe_margin_overflow"] += 1
                            violations.append({
                                "slide": visible_idx,
                                "rule": "safe_margin_overflow",
                                "severity": "warning",
                                "shape": sname or tag,
                                "detail": f"文本容器超出页面安全边距：{', '.join(overflows)}（文本片段：{combined_text[:20]}）。",
                                "suggestion": "微调容器定位或宽度，使其落于企业版心安全区内。",
                            })

                # 2) 字体白名单与最小字号审计（仅针对含实际文本的 run；顶/底页眉页脚导航区适用 min_footer_pt）
                is_chrome_region = bbox is not None and (bbox[1] >= canvas_h * 0.90 or (bbox[1] + bbox[3]) <= canvas_h * 0.14)
                min_pt_limit = cfg["min_footer_pt"] if is_chrome_region else cfg["min_body_pt"]
                for run in elem.findall(f".//{{{_NS_A}}}r"):
                    t_el = run.find(f"{{{_NS_A}}}t")
                    if t_el is None or not (t_el.text or "").strip():
                        continue
                    rpr = run.find(f"{{{_NS_A}}}rPr")
                    if rpr is None:
                        continue

                    if cfg["allowed_fonts_lower"]:
                        for f_tag in ("latin", "ea", "cs"):
                            fel = rpr.find(f"{{{_NS_A}}}{f_tag}")
                            if fel is None:
                                continue
                            raw_tf = _clean_text(fel.attrib.get("typeface"))
                            if not raw_tf:
                                continue
                            resolved_tf = theme_fonts.get(raw_tf, raw_tf)
                            if resolved_tf.startswith("+"):
                                continue
                            if resolved_tf.lower() not in cfg["allowed_fonts_lower"] and resolved_tf not in seen_fonts_on_slide:
                                seen_fonts_on_slide.add(resolved_tf)
                                rule_counts["unauthorized_font"] += 1
                                violations.append({
                                    "slide": visible_idx,
                                    "rule": "unauthorized_font",
                                    "severity": "error",
                                    "shape": sname or tag,
                                    "detail": f"使用未授权字体 '{resolved_tf}'（允许列表：{', '.join(cfg['allowed_fonts'][:6])}）。",
                                    "suggestion": f"将字体替换为企业授权字族 {cfg['allowed_fonts'][0]}。",
                                })

                    sz_raw = rpr.attrib.get("sz")
                    if sz_raw and sz_raw.isdigit():
                        pt_val = int(sz_raw) / 100.0
                        if pt_val + 0.05 < min_pt_limit:
                            rule_counts["font_size_below_min"] += 1
                            violations.append({
                                "slide": visible_idx,
                                "rule": "font_size_below_min",
                                "severity": "error",
                                "shape": sname or tag,
                                "detail": f"字号 {pt_val:.1f}pt 低于红线 {min_pt_limit:.1f}pt（文本：{(t_el.text or '').strip()[:18]}）。",
                                "suggestion": f"放大至 >= {min_pt_limit:.0f}pt 以保障投影可读性。",
                            })

                # 3) 品牌色板 CIELAB ΔE 审计
                if cfg["brand_colors"]:
                    for clr_el in elem.findall(f".//{{{_NS_A}}}srgbClr"):
                        hex_c = _norm_hex(clr_el.attrib.get("val"))
                        if not hex_c or hex_c in seen_colors_on_slide:
                            continue
                        if cfg["allow_neutrals"] and _chroma(hex_c) <= cfg["neutral_chroma_max"]:
                            continue
                        best_brand = min(cfg["brand_colors"], key=lambda bc: _delta_e76(hex_c, bc))
                        min_de = _delta_e76(hex_c, best_brand)
                        if min_de > cfg["max_delta_e"]:
                            seen_colors_on_slide.add(hex_c)
                            rule_counts["off_brand_color"] += 1
                            violations.append({
                                "slide": visible_idx,
                                "rule": "off_brand_color",
                                "severity": "warning",
                                "shape": sname or tag,
                                "detail": f"检测到非品牌色 #{hex_c}（距最近品牌色 #{best_brand} ΔE={min_de:.1f} > 容差 {cfg['max_delta_e']:.1f}）。",
                                "suggestion": f"建议收敛替换为品牌色 #{best_brand}。",
                            })

    # 客观扣分（每类设合理上限，确保总分反映真实合规水平）
    penalty = (
        min(35, rule_counts["unauthorized_font"] * 12)
        + min(25, rule_counts["off_brand_color"] * 6)
        + min(25, rule_counts["logo_zone_intrusion"] * 15)
        + min(15, rule_counts["safe_margin_overflow"] * 5)
        + min(25, rule_counts["font_size_below_min"] * 10)
    )
    score = max(0, 100 - penalty)
    error_count = sum(1 for v in violations if v["severity"] == "error")
    warning_count = sum(1 for v in violations if v["severity"] == "warning")

    return {
        "schema": SCHEMA_VERSION,
        "ok": error_count == 0 and warning_count == 0,
        "passed": error_count == 0,
        "brand_name": cfg["brand_name"],
        "pptx_path": str(deck_file),
        "slides_audited": visible_idx,
        "canvas_px": [canvas_w, canvas_h],
        "score": score,
        "error_count": error_count,
        "warning_count": warning_count,
        "rule_counts": rule_counts,
        "violations": violations,
    }


def build_brand_spec_from_palette(palette_name: str, *, brand_name: str = "") -> dict[str, Any]:
    """基于 yf-ppt 内置 20 套策展色板快速导出企业 `brand-spec.json` 模板。"""
    scripts_dir = Path(__file__).resolve().parent
    if str(scripts_dir) not in sys.path:
        sys.path.insert(0, str(scripts_dir))
    from motion_kit.palette import CURATED_PALETTES, build_aesthetic_palette

    key = str(palette_name or "").strip().lower()
    if key not in CURATED_PALETTES:
        raise ValueError(f"未知策展色板：{palette_name}（可选：{', '.join(sorted(CURATED_PALETTES))}）")
    preset = CURATED_PALETTES[key]
    pal = build_aesthetic_palette(
        accent_hex=preset["accent"],
        polarity=preset["polarity"],
        bg_hex=preset["bg"],
    )
    colors: list[str] = []
    for cand in (
        preset.get("bg"),
        preset.get("ink"),
        preset.get("accent"),
        *(pal.get("surfaces") or {}).values(),
        *(pal.get("semantic") or {}).values(),
        *(pal.get("chart_series") or ()),
    ):
        nh = _norm_hex(cand)
        if nh and f"#{nh}" not in colors:
            colors.append(f"#{nh}")
    return {
        "brand_name": brand_name or f"yf-ppt ({key})",
        "allowed_fonts": [
            "Noto Sans SC",
            "Noto Serif SC",
            "Source Han Sans SC",
            "Source Han Serif SC",
            "Inter",
            "Georgia",
            "Segoe UI",
            "Bahnschrift",
        ],
        "brand_colors": colors,
        "max_delta_e": 14.0,
        "allow_neutrals": True,
        "safe_margin_px": {"left": 48, "right": 48, "top": 36, "bottom": 36},
        "logo_zones": [],
        "min_body_pt": 14.0,
        "min_footer_pt": 11.0,
    }


def _atomic_write_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="\n") as fh:
        fh.write(json.dumps(payload, ensure_ascii=False, indent=2) + "\n")
    os.replace(tmp, path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="yf-ppt 企业品牌规范 JSON 自动审计器（纯标准库）")
    parser.add_argument("pptx", nargs="?", help="待审计的 .pptx 文件路径")
    parser.add_argument("--spec", help="企业品牌规范 JSON 文件路径")
    parser.add_argument("--init-spec", metavar="PALETTE", help="按内置色板名导出 brand-spec.json 模板")
    parser.add_argument("--out", help="可选：写入 JSON 报告或导出模板的路径")
    parser.add_argument("--strict", action="store_true", help="严格模式：存在 warning 也返回非零退出码")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON")
    args = parser.parse_args(argv)

    if args.init_spec:
        tpl = build_brand_spec_from_palette(args.init_spec)
        if args.out:
            _atomic_write_json(Path(args.out), tpl)
        print(json.dumps(tpl, ensure_ascii=False, indent=None if args.compact else 2))
        return 0

    if not args.pptx or not args.spec:
        parser.error("审计模式需要同时提供 pptx 路径与 --spec <brand-spec.json>。")

    report = audit_pptx_brand(args.pptx, args.spec)
    if args.out:
        _atomic_write_json(Path(args.out), report)
    print(json.dumps(report, ensure_ascii=False, indent=None if args.compact else 2))
    if args.strict:
        return 0 if report["ok"] else 1
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
