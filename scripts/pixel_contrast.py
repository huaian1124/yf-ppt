#!/usr/bin/env python3
"""压图/渐晕文字局部真像素 WCAG 对比度实测引擎。

将 verify_first_draft.py 静态 XML 无法判定的 `background_risks`（status="manual_review"）
结合本机 PowerPoint/WPS COM 或 Playwright 真实渲染 PNG，在文本框外围窄环与内部非前景像素中
采样真实局部背景亮度，计算实测最差与中位 WCAG 2.x 对比度，升级为 `pixel_pass` / `pixel_fail`。
绝不编造分数：找不到对应页图或采样区过小时诚实保留 `manual_review`。
"""
from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path
from typing import Any

from PIL import Image

_AUX_NAME_TOKENS = ("overview", "grayscale", "grid", "defect", "crop")
_PAGE_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"^(?:pptx|html|slide|com)-s0*(\d+)\.png$", re.I),
    re.compile(r"^slide[_-]?0*(\d+)\.png$", re.I),
    re.compile(r"^s0*(\d+)\.png$", re.I),
    re.compile(r"^page[_-]?0*(\d+)\.png$", re.I),
)


def _srgb_channel_to_linear(val_255: int) -> float:
    c = max(0.0, min(1.0, val_255 / 255.0))
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def wcag_luminance_rgb(r: int, g: int, b: int) -> float:
    """计算 sRGB (0..255) 的 WCAG 2.x 相对亮度（0.0 ~ 1.0）。"""
    return (
        0.2126 * _srgb_channel_to_linear(r)
        + 0.7152 * _srgb_channel_to_linear(g)
        + 0.0722 * _srgb_channel_to_linear(b)
    )


def _contrast_from_luma(la: float, lb: float) -> float:
    hi, lo = (la, lb) if la >= lb else (lb, la)
    return (hi + 0.05) / (lo + 0.05)


def wcag_contrast_rgb(fg: tuple[int, int, int], bg: tuple[int, int, int]) -> float:
    """计算前景色与背景色 RGB 三元组之间的精确 WCAG 2.x 对比度（1.0 ~ 21.0）。"""
    return _contrast_from_luma(wcag_luminance_rgb(*fg), wcag_luminance_rgb(*bg))


def _find_slide_png(render_dir: Path, page: int) -> Path | None:
    """按页码定位单页真实渲染 PNG（自动忽略总览/灰度/特写/-bg 辅助图）。"""
    if not render_dir.is_dir() or page < 1:
        return None
    # 优先匹配精确前缀命名，优先 pptx-sN（桌面真机渲染）> html-sN > slide-N > sN
    priority_names = (
        f"pptx-s{page}.png",
        f"pptx-s{page:02d}.png",
        f"com-s{page}.png",
        f"html-s{page}.png",
        f"html-s{page:02d}.png",
        f"slide-{page:02d}.png",
        f"slide-{page}.png",
        f"s{page:02d}.png",
        f"s{page}.png",
    )
    for name in priority_names:
        cand = render_dir / name
        if cand.is_file():
            return cand
    for p in sorted(render_dir.glob("*.png")):
        low = p.name.lower()
        if any(tok in low for tok in _AUX_NAME_TOKENS) or low.endswith("-bg.png"):
            continue
        for pat in _PAGE_PATTERNS:
            m = pat.match(p.name)
            if m and int(m.group(1)) == page:
                return p
    return None


def _percentile_sorted(vals: list[float], pct: float) -> float:
    if not vals:
        return 0.0
    if len(vals) == 1:
        return vals[0]
    pos = max(0.0, min(1.0, pct)) * (len(vals) - 1)
    lo = int(math.floor(pos))
    hi = min(len(vals) - 1, lo + 1)
    frac = pos - lo
    return vals[lo] * (1.0 - frac) + vals[hi] * frac


def _color_dist_sq(a: tuple[int, int, int], b: tuple[int, int, int]) -> int:
    dr = a[0] - b[0]
    dg = a[1] - b[1]
    db = a[2] - b[2]
    return dr * dr + dg * dg + db * db


def _extract_pixels_in_box(rgb_img: Image.Image, box: tuple[int, int, int, int], max_samples: int = 1600) -> list[tuple[int, int, int]]:
    x0, y0, x1, y1 = box
    if x1 <= x0 or y1 <= y0:
        return []
    crop = rgb_img.crop((x0, y0, x1, y1))
    cw, ch = crop.size
    total = cw * ch
    step = max(1, int(math.sqrt(total / max_samples))) if total > max_samples else 1
    raw = crop.tobytes()
    out: list[tuple[int, int, int]] = []
    for yy in range(0, ch, step):
        row_off = yy * cw * 3
        for xx in range(0, cw, step):
            idx = row_off + xx * 3
            out.append((raw[idx], raw[idx + 1], raw[idx + 2]))
    return out


def measure_region_contrast(
    img: Image.Image,
    bbox_pct: list[float] | tuple[float, ...],
    *,
    fg_rgb: tuple[int, int, int] | None = None,
    large_text: bool = False,
) -> dict[str, Any]:
    """在真实渲染图的指定 bbox_pct([x%, y%, w%, h%]) 区域实测文字与局部背景 WCAG 对比度。"""
    threshold = 3.0 if large_text else 4.5
    if not isinstance(bbox_pct, (list, tuple)) or len(bbox_pct) != 4:
        return {"status": "unmeasurable", "min_contrast": None, "threshold": threshold, "reason": "bbox_pct 格式非法"}
    try:
        xp, yp, wp, hp = (float(v) for v in bbox_pct)
    except (TypeError, ValueError):
        return {"status": "unmeasurable", "min_contrast": None, "threshold": threshold, "reason": "bbox_pct 含非数值"}

    iw, ih = img.size
    if iw < 16 or ih < 16:
        return {"status": "unmeasurable", "min_contrast": None, "threshold": threshold, "reason": "图像尺寸过小"}

    x0 = max(0, min(iw - 1, int(round(xp / 100.0 * iw))))
    y0 = max(0, min(ih - 1, int(round(yp / 100.0 * ih))))
    x1 = max(x0, min(iw, int(round((xp + wp) / 100.0 * iw))))
    y1 = max(y0, min(ih, int(round((yp + hp) / 100.0 * ih))))
    if (x1 - x0) < 4 or (y1 - y0) < 4:
        return {"status": "unmeasurable", "min_contrast": None, "threshold": threshold, "reason": "采样框像素尺寸过小"}

    rgb_img = img if img.mode == "RGB" else img.convert("RGB")
    inner_px = _extract_pixels_in_box(rgb_img, (x0, y0, x1, y1), max_samples=1600)

    # 采集文本框外围 4px 窄边框环（纯局部背景像素）
    pad = max(3, min(6, int(round(min(iw, ih) * 0.004))))
    hx0, hy0 = max(0, x0 - pad), max(0, y0 - pad)
    hx1, hy1 = min(iw, x1 + pad), min(ih, y1 + pad)
    halo_px: list[tuple[int, int, int]] = []
    if hy0 < y0:
        halo_px.extend(_extract_pixels_in_box(rgb_img, (hx0, hy0, hx1, y0), max_samples=400))
    if y1 < hy1:
        halo_px.extend(_extract_pixels_in_box(rgb_img, (hx0, y1, hx1, hy1), max_samples=400))
    if hx0 < x0:
        halo_px.extend(_extract_pixels_in_box(rgb_img, (hx0, y0, x0, y1), max_samples=400))
    if x1 < hx1:
        halo_px.extend(_extract_pixels_in_box(rgb_img, (x1, y0, hx1, y1), max_samples=400))

    if not inner_px and not halo_px:
        return {"status": "unmeasurable", "min_contrast": None, "threshold": threshold, "reason": "无有效像素"}

    if fg_rgb is not None:
        resolved_fg = (int(fg_rgb[0]), int(fg_rgb[1]), int(fg_rgb[2]))
        fg_source = "pptx_xml"
        # 剔除框内与文字前景色过于接近的像素，保留真实衬底像素
        inner_bg = [px for px in inner_px if _color_dist_sq(px, resolved_fg) >= 45 * 45]
        bg_samples = halo_px + inner_bg if len(halo_px) >= 16 else (inner_bg or halo_px or inner_px)
    else:
        fg_source = "image_estimate"
        bg_base = halo_px if len(halo_px) >= 16 else inner_px
        bg_lumas_est = sorted(wcag_luminance_rgb(*px) for px in bg_base)
        bg_med = _percentile_sorted(bg_lumas_est, 0.50)
        # 在框内找距离背景中位亮度最远的 5% 极端文字像素作为前景主色估计
        ranked_fg = sorted(inner_px, key=lambda px: abs(wcag_luminance_rgb(*px) - bg_med), reverse=True)
        top_k = max(1, min(len(ranked_fg), max(3, len(ranked_fg) // 20)))
        top_slice = ranked_fg[:top_k]
        resolved_fg = (
            round(sum(p[0] for p in top_slice) / top_k),
            round(sum(p[1] for p in top_slice) / top_k),
            round(sum(p[2] for p in top_slice) / top_k),
        )
        bg_samples = bg_base

    fg_luma = wcag_luminance_rgb(*resolved_fg)
    bg_lumas = sorted(wcag_luminance_rgb(*px) for px in bg_samples)
    p15 = _percentile_sorted(bg_lumas, 0.15)
    p50 = _percentile_sorted(bg_lumas, 0.50)
    p85 = _percentile_sorted(bg_lumas, 0.85)
    mean_l = sum(bg_lumas) / max(1, len(bg_lumas))
    var_l = sum((v - mean_l) ** 2 for v in bg_lumas) / max(1, len(bg_lumas))
    luma_std = math.sqrt(max(0.0, var_l))

    c_p15 = _contrast_from_luma(fg_luma, p15)
    c_p50 = _contrast_from_luma(fg_luma, p50)
    c_p85 = _contrast_from_luma(fg_luma, p85)
    min_c = min(c_p15, c_p50, c_p85)
    status = "pixel_pass" if min_c >= threshold else "pixel_fail"

    return {
        "status": status,
        "min_contrast": round(min_c, 2),
        "median_contrast": round(c_p50, 2),
        "threshold": threshold,
        "fg_rgb": list(resolved_fg),
        "fg_source": fg_source,
        "bg_luma_p15": round(p15, 4),
        "bg_luma_p85": round(p85, 4),
        "bg_luma_std": round(luma_std, 4),
        "sample_pixels": len(bg_samples),
    }


def _extract_pptx_text_styles(pptx_path: Path) -> dict[tuple[int, str], tuple[tuple[int, int, int] | None, bool]]:
    """可选从 PPTX 提取每页具名文本框的精确 sRGB 前景色与是否大字（无 python-pptx 时静默返回空）。"""
    styles: dict[tuple[int, str], tuple[tuple[int, int, int] | None, bool]] = {}
    if not pptx_path or not pptx_path.is_file():
        return styles
    try:
        from pptx import Presentation
    except ImportError:
        return styles

    ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    prs = Presentation(pptx_path)
    visible_page = 0
    for slide in prs.slides:
        if slide._element.get("show") in ("0", "false"):
            continue
        visible_page += 1
        for sh in slide.shapes:
            if not getattr(sh, "has_text_frame", False):
                continue
            fg_rgb: tuple[int, int, int] | None = None
            max_pt = 0.0
            any_bold = False
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if not (r.text or "").strip():
                        continue
                    if r.font.size is not None:
                        max_pt = max(max_pt, float(r.font.size.pt))
                    if r.font.bold:
                        any_bold = True
                    if fg_rgb is None:
                        r_pr = r._r.find(f"{ns_a}rPr")
                        if r_pr is not None:
                            srgb = r_pr.find(f"{ns_a}solidFill/{ns_a}srgbClr")
                            if srgb is not None and srgb.get("val"):
                                hx = srgb.get("val").strip()
                                if len(hx) == 6:
                                    try:
                                        fg_rgb = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
                                    except ValueError:
                                        pass
            is_large = (max_pt >= 24.0) or (max_pt >= 18.0 and any_bold)
            styles[(visible_page, str(sh.name))] = (fg_rgb, is_large)
    return styles


def audit_background_risks_pixels(
    render_dir: Path,
    risks: list[dict[str, Any]],
    *,
    pptx_path: Path | None = None,
) -> dict[str, Any]:
    """用真实渲染图逐条实测 background_risks 中的压图/渐晕文字对比度。"""
    pptx_styles = _extract_pptx_text_styles(pptx_path) if pptx_path else {}
    img_cache: dict[int, Image.Image | None] = {}
    items: list[dict[str, Any]] = []
    failed_items: list[dict[str, Any]] = []
    checked = passed = failed = unmeasured = 0

    try:
        for raw in risks or []:
            if not isinstance(raw, dict):
                continue
            entry = dict(raw)
            page = int(raw.get("page") or 0)
            bbox = raw.get("bbox_pct")
            if page < 1 or not isinstance(bbox, (list, tuple)) or len(bbox) != 4:
                unmeasured += 1
                items.append(entry)
                continue

            if page not in img_cache:
                png = _find_slide_png(render_dir, page)
                img_cache[page] = Image.open(png).convert("RGB") if png is not None else None

            im = img_cache[page]
            if im is None:
                unmeasured += 1
                items.append(entry)
                continue

            shape_name = str(raw.get("shape") or "")
            fg_rgb, is_large = pptx_styles.get((page, shape_name), (None, False))
            measured = measure_region_contrast(im, bbox, fg_rgb=fg_rgb, large_text=is_large)
            if measured["status"] == "unmeasurable":
                unmeasured += 1
                entry["pixel_audit"] = measured
                items.append(entry)
                continue

            checked += 1
            entry["status"] = measured["status"]
            entry["min_contrast"] = measured["min_contrast"]
            entry["threshold"] = measured["threshold"]
            entry["pixel_audit"] = measured
            if measured["status"] == "pixel_pass":
                passed += 1
                entry["suggestion"] = (
                    f"实测像素局部对比度 {measured['min_contrast']}:1（中位 {measured['median_contrast']}:1，"
                    f"达标阈值 {measured['threshold']}:1，来源 {measured['fg_source']}）。"
                )
            else:
                failed += 1
                entry["suggestion"] = (
                    f"实测像素局部对比度仅 {measured['min_contrast']}:1（低于 {measured['threshold']}:1 阈值），"
                    "请加深单向渐晕遮罩、调整落字位置至纯净区或提亮/加深字色。"
                )
                failed_items.append(entry)
            items.append(entry)
    finally:
        for im in img_cache.values():
            if im is not None:
                try:
                    im.close()
                except Exception:
                    pass

    return {
        "ok": True,
        "render_dir": str(render_dir),
        "total_risks": len(items),
        "checked": checked,
        "passed": passed,
        "failed": failed,
        "unmeasured": unmeasured,
        "failed_items": failed_items,
        "items": items,
    }


def _load_risks_from_report(report_path: Path) -> list[dict[str, Any]]:
    data = json.loads(report_path.read_text(encoding="utf-8-sig"))
    if isinstance(data, list):
        return [x for x in data if isinstance(x, dict)]
    if isinstance(data, dict):
        if isinstance(data.get("background_risks"), list):
            return data["background_risks"]
        q = data.get("quality")
        if isinstance(q, dict) and isinstance(q.get("background_risks"), list):
            return q["background_risks"]
    return []


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("render_dir", type=Path, help="包含单页渲染 PNG 的目录（如 com-renders 或 verify）")
    parser.add_argument("--report", type=Path, required=True, help="deck.first-draft.json 路径")
    parser.add_argument("--pptx", type=Path, default=None, help="可选：源 deck.pptx 路径，用于提取精确前景色与字号")
    parser.add_argument("--strict", action="store_true", help="存在 pixel_fail 时返回退出码 2")
    parser.add_argument("--compact", action="store_true", help="输出单行紧凑 JSON 摘要")
    args = parser.parse_args(argv)

    risks = _load_risks_from_report(args.report)
    res = audit_background_risks_pixels(args.render_dir, risks, pptx_path=args.pptx)
    if args.compact:
        slim = {
            "ok": res["ok"],
            "total_risks": res["total_risks"],
            "checked": res["checked"],
            "passed": res["passed"],
            "failed": res["failed"],
            "unmeasured": res["unmeasured"],
            "failed_summary": [
                {
                    "page": it.get("page"),
                    "shape": it.get("shape"),
                    "text": str(it.get("text") or "")[:36],
                    "min_contrast": it.get("min_contrast"),
                    "threshold": it.get("threshold"),
                }
                for it in res["failed_items"][:10]
            ],
        }
        print(json.dumps(slim, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    return 2 if (args.strict and res["failed"] > 0) else 0


if __name__ == "__main__":
    raise SystemExit(main())
