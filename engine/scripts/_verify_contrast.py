"""verify_deck 对比度与卡片包含审计子模块（纯 Pillow + 数学计算）。"""
from __future__ import annotations

import functools
import math
import statistics
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageStat

@functools.lru_cache(maxsize=4096)
def _wcag_contrast_rgb(fg_rgb: tuple, bg_rgb: tuple[int, int, int]) -> float:
    """按 W3C WCAG 2.1 相对亮度计算两色对比度（1.0 ~ 21.0）。"""
    if len(fg_rgb) == 4:
        alpha = fg_rgb[3]
        fg_rgb = tuple(round(f * alpha + b * (1 - alpha)) for f, b in zip(fg_rgb, bg_rgb))
    return _wcag_contrast_ratio(fg_rgb, bg_rgb)


def _suggest_region_direction(
    bg_img: Image.Image,
    fg_rgb: tuple,
    role: str,
) -> str:
    """评估四周边带对同一前景色的局部对比度，避开中心主体区域，给出可执行的移位或裁剪方向。"""
    if role == "line":
        return "提高细线/轮廓与背景的明暗差，或移除冲突底纹，保持实心与空心可辨。"
    w, h = bg_img.size
    bands = {
        "上方": (int(w * 0.08), int(h * 0.04), int(w * 0.92), max(int(h * 0.04) + 8, int(h * 0.22))),
        "下方": (int(w * 0.08), int(h * 0.78), int(w * 0.92), max(int(h * 0.78) + 8, int(h * 0.96))),
        "左侧": (int(w * 0.04), int(h * 0.14), max(int(w * 0.04) + 8, int(w * 0.28)), int(h * 0.86)),
        "右侧": (int(w * 0.72), int(h * 0.14), max(int(w * 0.72) + 8, int(w * 0.96)), int(h * 0.86)),
    }
    px = bg_img.load()
    best_side, best_min = "", 0.0
    for side, (x0, y0, x1, y1) in bands.items():
        sx = max(4, (x1 - x0) // 16)
        sy = max(4, (y1 - y0) // 10)
        ratios = [
            _wcag_contrast_rgb(fg_rgb, px[ix, iy][:3])
            for ix in range(max(0, x0), min(w, x1), sx)
            for iy in range(max(0, y0), min(h, y1), sy)
        ]
        if ratios:
            low = min(ratios)
            if low > best_min:
                best_min = low
                best_side = side
    if best_side and best_min >= 4.5:
        return f"可将文字移至页面{best_side}较干净区域（最低对比约 {best_min:.1f}:1），或向反方向微调背景裁剪以保留中心主体。"
    if best_side:
        return f"周边以{best_side}相对更干净（最低约 {best_min:.1f}:1）；建议优先调整图片裁剪/换图或将标题移到图外，其次再在文字接触区加局部渐变遮罩。"
    return "建议将文字移至干净区域或调整背景裁剪（保留中心主体），勿遮盖证据原图。"


def analyze_region_background_risks(
    bg_img: Image.Image,
    targets: list[dict[str, Any]],
    *,
    slide_number: int = 1,
    bg_image_path: str | None = None,
) -> list[dict[str, Any]]:
    """按目标 bbox 采样隐藏前景后的真实背景像素，输出低对比局部区域、实测比值与调整方向。"""
    rgb_img = bg_img.convert("RGB")
    w, h = rgb_img.size
    px = rgb_img.load()
    risks: list[dict[str, Any]] = []
    # 同一页、同一前景色共用四周取样，避免为每一个标签重扫。
    suggest = functools.cache(functools.partial(_suggest_region_direction, rgb_img))
    for item in targets:
        bbox = item.get("bbox") or [0, 0, 0, 0]
        fg = item.get("fg_rgb")
        role = str(item.get("role") or "text")
        threshold = float(item.get("threshold") or (3.0 if role == "line" else 4.5))
        sample_mode = str(item.get("sample_mode") or ("edge" if role == "line" else "area"))
        x0 = max(0, int(bbox[0]))
        y0 = max(0, int(bbox[1]))
        x1 = max(x0, min(w, int(bbox[2])))
        y1 = max(y0, min(h, int(bbox[3])))
        if not fg or len(fg) < 3 or x1 <= x0 or y1 <= y0:
            risks.append({
                "slide": slide_number,
                "role": role,
                "selector": str(item.get("selector") or ""),
                "text": str(item.get("text") or "")[:40],
                "bbox": [int(v) for v in bbox[:4]],
                "min_contrast": None,
                "max_contrast": None,
                "threshold": threshold,
                "status": "manual_review",
                "suggestion": "无法还原该区域有效底色，请人工核对成图，不编造对比度分数。",
                "bg_image": bg_image_path,
            })
            continue
        fg_rgb = tuple(map(int, fg[:3]))
        if item.get("alpha", 1) < 1:
            fg_rgb += (item["alpha"],)
        ratios: list[float] = []
        if sample_mode == "edge":
            step_x = max(1, (x1 - x0) // 48)
            step_y = max(1, (y1 - y0) // 48)
            for ix in range(x0, x1, step_x):
                ratios.append(_wcag_contrast_rgb(fg_rgb, px[ix, y0][:3]))
                ratios.append(_wcag_contrast_rgb(fg_rgb, px[ix, max(y0, y1 - 1)][:3]))
            for iy in range(y0, y1, step_y):
                ratios.append(_wcag_contrast_rgb(fg_rgb, px[x0, iy][:3]))
                ratios.append(_wcag_contrast_rgb(fg_rgb, px[max(x0, x1 - 1), iy][:3]))
        else:
            step_x = max(2, (x1 - x0) // 64)
            step_y = max(2, (y1 - y0) // 36)
            for ix in range(x0, x1, step_x):
                for iy in range(y0, y1, step_y):
                    ratios.append(_wcag_contrast_rgb(fg_rgb, px[ix, iy][:3]))
        if not ratios:
            continue
        lo, hi = round(min(ratios), 2), round(max(ratios), 2)
        if lo < threshold:
            risks.append({
                "slide": slide_number,
                "role": role,
                "selector": str(item.get("selector") or ""),
                "text": str(item.get("text") or "")[:40],
                "bbox": [x0, y0, x1, y1],
                "min_contrast": lo,
                "max_contrast": hi,
                "threshold": threshold,
                "status": "low_contrast",
                "suggestion": suggest(fg_rgb, role),
                "bg_image": bg_image_path,
            })
    return risks



@functools.lru_cache(maxsize=512)
def _srgb_channel_to_linear(channel: float) -> float:
    v = max(0.0, min(1.0, float(channel) / 255.0))
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def _wcag_contrast_ratio(
    rgb1: tuple[float, float, float],
    rgb2: tuple[float, float, float],
) -> float:
    l1 = (
        0.2126 * _srgb_channel_to_linear(rgb1[0])
        + 0.7152 * _srgb_channel_to_linear(rgb1[1])
        + 0.0722 * _srgb_channel_to_linear(rgb1[2])
    )
    l2 = (
        0.2126 * _srgb_channel_to_linear(rgb2[0])
        + 0.7152 * _srgb_channel_to_linear(rgb2[1])
        + 0.0722 * _srgb_channel_to_linear(rgb2[2])
    )
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def _rgb_strip_stats(
    samples: list[tuple[int, int, int]],
) -> tuple[tuple[float, float, float], float] | None:
    if not samples:
        return None
    rs = [p[0] for p in samples]
    gs = [p[1] for p in samples]
    bs = [p[2] for p in samples]
    med = (float(statistics.median(rs)), float(statistics.median(gs)), float(statistics.median(bs)))
    if len(samples) < 2:
        return med, 0.0
    max_std = max(statistics.pstdev(rs), statistics.pstdev(gs), statistics.pstdev(bs))
    return med, float(max_std)


def evaluate_rendered_text_contrast(
    shot_path: Path,
    text_boxes: list[dict[str, Any]],
    *,
    canvas_w: int = 1920,
    canvas_h: int = 1080,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Check rendered-pixel WCAG 2.1 contrast for visible text boxes against their local outer band.

    Returns `(blocking_hits, warning_hits)`:
      - blocking (`low-contrast-text`): min segment contrast < 2.2 on a locally uniform backdrop.
      - warning (`borderline-contrast-text`): 2.2 <= min segment contrast < 3.0 for fontSize >= 20.
    """
    blocking_hits: list[dict[str, Any]] = []
    warning_hits: list[dict[str, Any]] = []
    if not text_boxes or not shot_path or not Path(shot_path).is_file():
        return blocking_hits, warning_hits

    try:
        with Image.open(shot_path) as raw_im:
            rgb_im = raw_im.convert("RGB")
            img_w, img_h = rgb_im.size
            px = rgb_im.load()
    except Exception:
        return blocking_hits, warning_hits

    if img_w < 8 or img_h < 8:
        return blocking_hits, warning_hits

    sx = img_w / float(max(1, canvas_w))
    sy = img_h / float(max(1, canvas_h))

    for tb in text_boxes:
        if not isinstance(tb, dict):
            continue
        text = str(tb.get("text") or "").strip()
        if not text:
            continue
        color_rgb = tb.get("colorRgb")
        if not isinstance(color_rgb, (list, tuple)) or len(color_rgb) < 3:
            continue
        try:
            tr, tg, tb_c = float(color_rgb[0]), float(color_rgb[1]), float(color_rgb[2])
            x = float(tb.get("x", 0.0))
            y = float(tb.get("y", 0.0))
            w = float(tb.get("w", 0.0))
            h = float(tb.get("h", 0.0))
            font_size = float(tb.get("fontSize", 0.0))
            alpha = max(0.0, min(1.0, float(tb.get("alpha", 1.0))))
        except (TypeError, ValueError):
            continue

        if font_size < 12.0 or w < 4.0 or h < 4.0:
            continue
        if x + w <= 0.0 or y + h <= 0.0 or x >= canvas_w or y >= canvas_h:
            continue

        cx0 = max(0.0, x)
        cy0 = max(0.0, y)
        cx1 = min(float(canvas_w), x + w)
        cy1 = min(float(canvas_h), y + h)
        eff_w = cx1 - cx0
        eff_h = cy1 - cy0
        if eff_w < 4.0 or eff_h < 4.0:
            continue

        ty0 = max(0, min(img_h - 1, int(round(cy0 * sy))))
        ty1 = max(ty0 + 1, min(img_h, int(round(cy1 * sy))))

        if eff_w < 160.0:
            n_segs = 1
        elif eff_w < 360.0:
            n_segs = 2
        else:
            n_segs = 3

        worst_contrast: float | None = None
        worst_bg: tuple[float, float, float] | None = None
        worst_seg_idx = 0

        for seg_idx in range(n_segs):
            seg_x0 = max(0, min(img_w - 1, int(round((cx0 + eff_w * seg_idx / n_segs) * sx))))
            seg_x1 = max(seg_x0 + 1, min(img_w, int(round((cx0 + eff_w * (seg_idx + 1) / n_segs) * sx))))
            col_step = max(1, (seg_x1 - seg_x0) // 40)

            top_rows = range(max(0, ty0 - 6), max(0, ty0 - 1))
            bot_rows = range(min(img_h, ty1 + 2), min(img_h, ty1 + 7))

            top_samples = [px[xx, yy] for yy in top_rows for xx in range(seg_x0, seg_x1, col_step)]
            bot_samples = [px[xx, yy] for yy in bot_rows for xx in range(seg_x0, seg_x1, col_step)]

            if not top_samples and not bot_samples:
                row_step = max(1, (ty1 - ty0) // 20)
                left_cols = range(max(0, seg_x0 - 5), max(0, seg_x0 - 1))
                right_cols = range(min(img_w, seg_x1 + 2), min(img_w, seg_x1 + 6))
                top_samples = [px[xx, yy] for yy in range(ty0, ty1, row_step) for xx in left_cols]
                bot_samples = [px[xx, yy] for yy in range(ty0, ty1, row_step) for xx in right_cols]

            combined = top_samples + bot_samples
            if not combined:
                continue

            comb_stat = _rgb_strip_stats(combined)
            top_stat = _rgb_strip_stats(top_samples)
            bot_stat = _rgb_strip_stats(bot_samples)

            bg_med: tuple[float, float, float] | None = None
            if comb_stat is not None and comb_stat[1] < 36.0:
                bg_med = comb_stat[0]
            elif top_stat is not None and bot_stat is not None:
                top_ok = top_stat[1] < 36.0
                bot_ok = bot_stat[1] < 36.0
                if top_ok and not bot_ok:
                    bg_med = top_stat[0]
                elif bot_ok and not top_ok:
                    bg_med = bot_stat[0]
                elif top_ok and bot_ok:
                    # Text straddles a sharp horizontal seam (e.g. tight card header): use higher-contrast side.
                    t_eff = (
                        tr * alpha + top_stat[0][0] * (1.0 - alpha),
                        tg * alpha + top_stat[0][1] * (1.0 - alpha),
                        tb_c * alpha + top_stat[0][2] * (1.0 - alpha),
                    )
                    b_eff = (
                        tr * alpha + bot_stat[0][0] * (1.0 - alpha),
                        tg * alpha + bot_stat[0][1] * (1.0 - alpha),
                        tb_c * alpha + bot_stat[0][2] * (1.0 - alpha),
                    )
                    bg_med = (
                        top_stat[0]
                        if _wcag_contrast_ratio(t_eff, top_stat[0]) >= _wcag_contrast_ratio(b_eff, bot_stat[0])
                        else bot_stat[0]
                    )
            elif top_stat is not None and top_stat[1] < 36.0:
                bg_med = top_stat[0]
            elif bot_stat is not None and bot_stat[1] < 36.0:
                bg_med = bot_stat[0]

            if bg_med is None:
                continue

            eff_text = (
                tr * alpha + bg_med[0] * (1.0 - alpha),
                tg * alpha + bg_med[1] * (1.0 - alpha),
                tb_c * alpha + bg_med[2] * (1.0 - alpha),
            )
            contrast = _wcag_contrast_ratio(eff_text, bg_med)

            # Guard against tight high-contrast pills/badges where the 2..6px outer band steps
            # outside the badge onto the slide canvas: if >=25% of pixels inside the text box
            # already provide >=3.0:1 contrast against the text color, it sits on a local badge.
            if contrast < 3.0:
                ix_step = max(1, (seg_x1 - seg_x0) // 20)
                iy_step = max(1, (ty1 - ty0) // 12)
                inner_total = 0
                inner_high = 0
                for yy in range(ty0, ty1, iy_step):
                    for xx in range(seg_x0, seg_x1, ix_step):
                        inner_total += 1
                        bg_px = px[xx, yy]
                        if alpha < 0.999:
                            fg_eff = (
                                tr * alpha + bg_px[0] * (1.0 - alpha),
                                tg * alpha + bg_px[1] * (1.0 - alpha),
                                tb_c * alpha + bg_px[2] * (1.0 - alpha),
                            )
                        else:
                            fg_eff = (tr, tg, tb_c)
                        if _wcag_contrast_ratio(fg_eff, bg_px) >= 3.0:
                            inner_high += 1
                if inner_total > 0 and (inner_high / float(inner_total)) >= 0.25:
                    continue

            if worst_contrast is None or contrast < worst_contrast:
                worst_contrast = contrast
                worst_bg = bg_med
                worst_seg_idx = seg_idx

        if worst_contrast is None or worst_bg is None:
            continue

        hit = {
            "id": str(tb.get("id") or ""),
            "text": text[:60],
            "x": round(x, 1),
            "y": round(y, 1),
            "w": round(w, 1),
            "h": round(h, 1),
            "font_size": round(font_size, 1),
            "text_rgb": [int(round(tr)), int(round(tg)), int(round(tb_c))],
            "bg_rgb": [int(round(c)) for c in worst_bg],
            "contrast": round(worst_contrast, 2),
            "segment": worst_seg_idx,
            "segments": n_segs,
        }
        if worst_contrast < 2.2:
            blocking_hits.append({"code": "low-contrast-text", **hit})
        elif worst_contrast < 3.0 and font_size >= 20.0:
            warning_hits.append({"code": "borderline-contrast-text", **hit})

    return blocking_hits, warning_hits


def evaluate_text_card_containment(
    text_boxes: list[dict[str, Any]],
    visual_cards: list[dict[str, Any]],
    *,
    canvas_w: int = 1920,
) -> list[dict[str, Any]]:
    """Detect visible text boxes overflowing their enclosing nested or flat-sibling visual card."""
    hits: list[dict[str, Any]] = []
    if not text_boxes or not visual_cards:
        return hits

    card_by_id: dict[str, dict[str, Any]] = {}
    parsed_cards: list[dict[str, Any]] = []
    for c in visual_cards:
        if not isinstance(c, dict):
            continue
        try:
            cid = str(c.get("id") or "")
            cx = float(c["x"])
            cy = float(c["y"])
            cw = float(c["w"])
            ch = float(c["h"])
            c_order = int(c.get("domOrder", 0))
        except (KeyError, TypeError, ValueError):
            continue
        if cw <= 0.0 or ch <= 0.0:
            continue
        entry = {"id": cid, "x": cx, "y": cy, "w": cw, "h": ch, "area": cw * ch, "domOrder": c_order}
        parsed_cards.append(entry)
        if cid:
            card_by_id[cid] = entry

    if not parsed_cards:
        return hits

    for tb in text_boxes:
        if not isinstance(tb, dict):
            continue
        text = str(tb.get("text") or "").strip()
        if len(text) < 2:
            continue
        try:
            tx = float(tb["x"])
            ty = float(tb["y"])
            tw = float(tb["w"])
            th = float(tb["h"])
            font_size = float(tb.get("fontSize", 0.0))
            tb_order = int(tb.get("domOrder", 0))
        except (KeyError, TypeError, ValueError):
            continue
        if font_size < 14.0 or tw <= 0.0 or th <= 0.0:
            continue

        ancestor_ids = {str(cid) for cid in (tb.get("ancestorCardIds") or []) if cid is not None}
        candidates: list[dict[str, Any]] = []
        seen_ids: set[str] = set()

        for cid in ancestor_ids:
            card = card_by_id.get(cid)
            if card is not None:
                candidates.append(card)
                seen_ids.add(cid)

        anchor_x = tx + min(12.0, tw * 0.2)
        anchor_y = ty + th * 0.5
        for card in parsed_cards:
            if card["id"] and card["id"] in seen_ids:
                continue
            if card["domOrder"] >= tb_order:
                continue
            cx, cy, cw, ch = card["x"], card["y"], card["w"], card["h"]
            if not (cx <= anchor_x <= cx + cw and cy <= anchor_y <= cy + ch):
                continue
            v_overlap = max(0.0, min(ty + th, cy + ch) - max(ty, cy))
            if v_overlap >= 0.60 * th:
                candidates.append(card)

        if not candidates:
            continue

        # Filter out tiny left accent bars/pills and intentional full-canvas centered multi-column titles.
        eligible: list[dict[str, Any]] = []
        tb_mid_x = tx + tw * 0.5
        for card in candidates:
            cw = card["w"]
            is_ancestor = bool(card["id"] and card["id"] in ancestor_ids)
            if cw < 200.0 and tw > cw * 1.35:
                continue
            if (
                not is_ancestor
                and tw > cw * 1.5
                and font_size >= 36.0
                and abs(tb_mid_x - canvas_w * 0.5) <= canvas_w * 0.12
            ):
                continue
            eligible.append(card)

        if not eligible:
            continue

        tightest = min(eligible, key=lambda c: c["area"])
        overflow_right = (tx + tw) - (tightest["x"] + tightest["w"])
        overflow_bottom = (ty + th) - (tightest["y"] + tightest["h"])
        if overflow_right > 18.0 or overflow_bottom > 18.0:
            is_nowrap = bool(tb.get("isNowrap"))
            hits.append(
                {
                    "code": "text-overflows-card",
                    "id": str(tb.get("id") or ""),
                    "card_id": tightest["id"],
                    "text": text[:60],
                    "bbox": [tx, ty, tx + tw, ty + th],
                    "overflow_right_px": round(max(0.0, overflow_right), 1),
                    "overflow_bottom_px": round(max(0.0, overflow_bottom), 1),
                    "is_nowrap": is_nowrap,
                    "hint": (
                        "Remove `white-space: nowrap`, wrap inside the card container, or widen the card."
                        if is_nowrap
                        else "Wrap or shorten the text inside the card container, or widen the card."
                    ),
                }
            )

    return hits


