"""verify_deck 视觉保真度、CIE76 色差、拼图与对照图匹配子模块。"""
from __future__ import annotations

import html
import math
import os
import re
import statistics
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageStat

import crop_asset as ca
import measure_slide_layout as msl

def _infer_serve_root(html_path: Path, spec_path: Path | None) -> tuple[Path, str]:
    html_abs = html_path.resolve()
    candidates = [html_abs.parent]
    if html_abs.parent.parent != html_abs.parent:
        candidates.append(html_abs.parent.parent)
    if spec_path:
        spec_abs = spec_path.resolve()
        try:
            common = Path(os.path.commonpath([str(html_abs.parent), str(spec_abs.parent)]))
            candidates.append(common)
        except ValueError:
            pass
    # Prefer the ancestor containing both html and assets/ or spec/
    root = html_abs.parent
    for cand in candidates:
        if (cand / "assets").is_dir() or (cand / "spec").is_dir():
            root = cand
            break
    rel_url = html_abs.relative_to(root).as_posix()
    return root, rel_url



def _load_font(size: int) -> Any:
    from PIL import ImageFont

    candidates = [
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/arial.ttf",
    ]
    for path in candidates:
        if Path(path).is_file():
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def mean_pixel_diff_pct(img_a: Path, img_b: Path) -> float | None:
    from PIL import Image, ImageChops

    if not img_a.is_file() or not img_b.is_file():
        return None
    a = Image.open(img_a).convert("RGB")
    b = Image.open(img_b).convert("RGB")
    if a.size != b.size:
        b = b.resize(a.size, Image.Resampling.LANCZOS)
    diff = ImageChops.difference(a, b)
    hist = diff.histogram()
    total_vals = a.size[0] * a.size[1] * 3
    changed = sum(hist[i] for c in range(3) for i in range(c * 256 + 13, (c + 1) * 256))
    return round(100.0 * changed / total_vals, 2)


def stitch_side_by_side(
    pairs: list[tuple[Path | None, str, Path | None, str]],
    out_path: Path,
    title: str,
    cell_width: int = 960,
    canvas_width: int | None = None,
    canvas_height: int | None = None,
    diff_pcts: list[float | None] | None = None,
) -> Path:
    from PIL import Image, ImageDraw

    cw = int(canvas_width) if canvas_width and canvas_width > 0 else 0
    ch = int(canvas_height) if canvas_height and canvas_height > 0 else 0
    if cw <= 0 or ch <= 0:
        for lp, _, rp, _ in pairs:
            for cand in (rp, lp):
                if cand and cand.is_file():
                    try:
                        with Image.open(cand) as im:
                            cw, ch, _ = msl.resolve_measure_canvas(im.width, im.height)
                            break
                    except Exception:
                        pass
            if cw > 0 and ch > 0:
                break
    if cw <= 0 or ch <= 0:
        cw, ch = 1920, 1080
    cell_height = round(cell_width * ch / cw)
    pad = 24
    gap = 20
    header_h = 56
    label_h = 34

    canvas_w = pad * 2 + cell_width * 2 + gap
    row_h = label_h + cell_height + pad
    canvas_h = header_h + pad + len(pairs) * row_h

    canvas = Image.new("RGB", (canvas_w, canvas_h), (11, 18, 32))
    draw = ImageDraw.Draw(canvas)
    title_font = _load_font(22)
    label_font = _load_font(16)

    draw.rectangle([0, 0, canvas_w, header_h], fill=(15, 23, 42))
    draw.text((pad, 15), title, fill=(241, 245, 249), font=title_font)

    for row_idx, (left_path, left_label, right_path, right_label) in enumerate(pairs):
        y0 = header_h + pad + row_idx * row_h
        if diff_pcts is not None and row_idx < len(diff_pcts):
            diff_pct = diff_pcts[row_idx]
        else:
            diff_pct = (
                mean_pixel_diff_pct(left_path, right_path)
                if (left_path and right_path)
                else None
            )
        diff_note = f"  [diff >12: {diff_pct}%]" if diff_pct is not None else ""

        for col_idx, (img_path, label) in enumerate([(left_path, left_label), (right_path, right_label + diff_note)]):
            x0 = pad + col_idx * (cell_width + gap)
            draw.rectangle([x0, y0, x0 + cell_width, y0 + label_h], fill=(20, 30, 51))
            draw.text((x0 + 12, y0 + 7), label, fill=(203, 213, 225), font=label_font)

            box_y = y0 + label_h
            if img_path and img_path.is_file():
                im = Image.open(img_path).convert("RGB")
                if im.size != (cell_width, cell_height):
                    im = im.resize((cell_width, cell_height), Image.Resampling.LANCZOS)
                canvas.paste(im, (x0, box_y))
            else:
                draw.rectangle([x0, box_y, x0 + cell_width, box_y + cell_height], fill=(30, 41, 59))
                draw.text((x0 + 24, box_y + 24), f"MISSING: {img_path}", fill=(248, 113, 113), font=label_font)

            draw.rectangle([x0, y0, x0 + cell_width, box_y + cell_height], outline=(51, 65, 85), width=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path, compress_level=1)
    return out_path


def find_reference_images(ref_dir: Path, slide_count: int) -> list[Path | None]:
    if not ref_dir.is_dir():
        return [None] * slide_count

    image_exts = {".png", ".jpg", ".jpeg", ".webp"}
    candidates = [
        p for p in sorted(ref_dir.iterdir())
        if p.is_file()
        and p.suffix.lower() in image_exts
        and not p.name.lower().endswith(".preview.webp")
        and not any(skip in p.stem.lower() for skip in ("overview", "2x2", "grid", "sheet", "compare", "preview"))
    ]

    matched: list[Path | None] = []
    for idx in range(1, slide_count + 1):
        pat = re.compile(rf"(?:^|[^0-9])(?:s|slide)?0?{idx}(?:[^0-9]|$)", re.IGNORECASE)
        hits = [p for p in candidates if pat.search(p.stem)]
        if hits:
            matched.append(hits[-1])
        elif idx <= len(candidates):
            matched.append(candidates[idx - 1])
        else:
            matched.append(None)
    return matched


BG_DELTA_E_THRESHOLD = 12.0
BG_TEXTURE_REF_MIN = 1.85
BG_TEXTURE_HTML_FLAT_MAX = 0.90
BG_TEXTURE_RATIO_MIN = 0.48
HEADLINE_HEIGHT_RATIO_MIN = 0.80
HEADLINE_INK_WEIGHT_RATIO_MIN = 0.70
EXTRA_TEXT_RATIO_MAX = 1.30

_HEADLINE_WINDOWS: list[tuple[str, int, int, int, int, float, int | None, int | None]] = [
    ("left_narrow", 14, 156, 33, 156, 1.08, 440, None),
    ("left", 14, 240, 33, 175, 1.12, 440, None),
    ("left_wide", 14, 336, 33, 175, 1.04, 440, None),
    ("right_narrow", 280, 466, 33, 175, 1.08, None, 1080),
    ("right", 240, 466, 33, 175, 1.05, None, 920),
    ("full", 14, 466, 33, 156, 0.96, None, None),
    ("bot_left", 14, 260, 115, 248, 0.94, 440, None),
]


def _rgb_to_lab(rgb: tuple[int, int, int]) -> tuple[float, float, float]:
    def _lin(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4

    r, g, b = _lin(rgb[0]), _lin(rgb[1]), _lin(rgb[2])
    x = (r * 0.4124564 + g * 0.3575761 + b * 0.1804375) / 0.95047
    y = (r * 0.2126729 + g * 0.7151522 + b * 0.0721750) / 1.00000
    z = (r * 0.0193339 + g * 0.1191920 + b * 0.9503041) / 1.08883

    def _f(t: float) -> float:
        return t ** (1.0 / 3.0) if t > 0.008856 else (7.787 * t + 16.0 / 116.0)

    fx, fy, fz = _f(x), _f(y), _f(z)
    return (116.0 * fy - 16.0, 500.0 * (fx - fy), 200.0 * (fy - fz))


def delta_e_cie76(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    l1, a1, b1 = _rgb_to_lab(rgb1)
    l2, a2, b2 = _rgb_to_lab(rgb2)
    return math.sqrt((l1 - l2) ** 2 + (a1 - a2) ** 2 + (b1 - b2) ** 2)


def _compare_slide_backgrounds(
    r_w: Image.Image,
    r_rgb: Image.Image,
    h_w: Image.Image,
    h_rgb: Image.Image,
) -> dict[str, Any]:
    r_bg = msl._extract_background_and_gradient(r_w, raw_rgb=r_rgb)
    h_bg = msl._extract_background_and_gradient(h_w, raw_rgb=h_rgb)
    if r_bg["polarity"] != h_bg["polarity"]:
        ww, wh = r_w.width, r_w.height
        pw = max(6, round(20 * ww / 480))
        ph = max(6, round(14 * wh / 270))
        joint: list[tuple[dict[str, Any], dict[str, Any]]] = []
        for y_base in (4, 36, 72, 112, 148):
            y = round(y_base * wh / 270)
            for x_base in (4, 64, 140, 220, 300, 380, 456):
                x = round(x_base * ww / 480)
                rp = msl._sample_patch(r_w, x, y, pw, ph)
                hp = msl._sample_patch(h_w, x, y, pw, ph)
                if rp["std"] <= 14.0 and hp["std"] <= 14.0:
                    joint.append((rp, hp))
        if len(joint) >= 3:
            r_med = (
                int(round(statistics.median(p[0]["rgb"][0] for p in joint))),
                int(round(statistics.median(p[0]["rgb"][1] for p in joint))),
                int(round(statistics.median(p[0]["rgb"][2] for p in joint))),
            )
            h_med = (
                int(round(statistics.median(p[1]["rgb"][0] for p in joint))),
                int(round(statistics.median(p[1]["rgb"][1] for p in joint))),
                int(round(statistics.median(p[1]["rgb"][2] for p in joint))),
            )
            if (msl._luminance(r_med) >= 0.5) == (msl._luminance(h_med) >= 0.5):
                r_tex = round(
                    float(
                        statistics.median(
                            msl._patch_texture_energy(r_rgb, p[0]["rect_work"], work_size=(ww, wh)) for p in joint
                        )
                    ),
                    2,
                )
                h_tex = round(
                    float(
                        statistics.median(
                            msl._patch_texture_energy(h_rgb, p[1]["rect_work"], work_size=(ww, wh)) for p in joint
                        )
                    ),
                    2,
                )
                return {
                    "ref_bg_rgb": r_med,
                    "html_bg_rgb": h_med,
                    "ref_bg_hex": msl._rgb_to_hex(r_med),
                    "html_bg_hex": msl._rgb_to_hex(h_med),
                    "delta_e": round(delta_e_cie76(r_med, h_med), 2),
                    "ref_texture": r_tex,
                    "html_texture": h_tex,
                }
    return {
        "ref_bg_rgb": r_bg["bg_rgb"],
        "html_bg_rgb": h_bg["bg_rgb"],
        "ref_bg_hex": r_bg["bg_hex"],
        "html_bg_hex": h_bg["bg_hex"],
        "delta_e": round(delta_e_cie76(r_bg["bg_rgb"], h_bg["bg_rgb"]), 2),
        "ref_texture": r_bg["bg_texture_energy"],
        "html_texture": h_bg["bg_texture_energy"],
    }


def _get_zone_bg_and_masks(
    im: Image.Image,
    wx0: int,
    wy0: int,
    wx1: int,
    wy1: int,
) -> tuple[tuple[int, int, int], str, Image.Image, Image.Image]:
    patches = []
    step_x = max(8, (wx1 - wx0) // 6)
    step_y = max(8, (wy1 - wy0) // 5)
    for y in range(max(2, wy0 - 10), min(im.height - 14, wy1 + 4), step_y):
        for x in range(wx0, max(wx0 + 1, wx1 - 16), step_x):
            patches.append(msl._sample_patch(im, x, y, 16, 12))
    smooth = [p for p in patches if p["std"] <= 16.0] or sorted(patches, key=lambda p: p["std"])[:5]
    best_cluster: list[dict[str, Any]] = []
    for seed in smooth:
        cl = [p for p in smooth if msl._rgb_dist(seed["rgb"], p["rgb"]) <= 28.0]
        if len(cl) > len(best_cluster):
            best_cluster = cl
    bg_rgb = (
        int(round(statistics.median(p["rgb"][0] for p in best_cluster))),
        int(round(statistics.median(p["rgb"][1] for p in best_cluster))),
        int(round(statistics.median(p["rgb"][2] for p in best_cluster))),
    )
    pol = "light" if msl._luminance(bg_rgb) >= 0.5 else "dark"
    gray = im.convert("L")
    bg_l = int(round(msl._luminance(bg_rgb) * 255.0))
    if pol == "light":
        ink_cut = max(20, bg_l - 62)
        lum_mask = gray.point(lambda v: 255 if v < ink_cut else 0)
    else:
        ink_cut = min(235, bg_l + 62)
        lum_mask = gray.point(lambda v: 255 if v > ink_cut else 0)
    bg_im = Image.new("RGB", im.size, bg_rgb)
    diff = ImageChops.difference(im, bg_im)
    r_d, g_d, b_d = diff.split()
    max_d = ImageChops.lighter(ImageChops.lighter(r_d, g_d), b_d)
    bg_near_mask = max_d.point(lambda v: 255 if v <= 42 else 0)
    if pol == "dark":
        chroma_mask = max_d.point(lambda v: 255 if v > 108 else 0)
        ink_mask = ImageChops.lighter(lum_mask, chroma_mask)
    else:
        ink_mask = lum_mask
    return bg_rgb, pol, ink_mask, bg_near_mask


def _split_merged_bands(rc: list[int], raw_bands: list[tuple[int, int]]) -> list[tuple[int, int]]:
    queue = list(raw_bands)
    for _ in range(3):
        next_bands: list[tuple[int, int]] = []
        changed = False
        for s, e in queue:
            span = e - s
            if 26 <= span <= 130:
                mid0 = s + max(6, int(span * 0.25))
                mid1 = e - max(6, int(span * 0.25))
                if mid1 > mid0:
                    min_idx = min(range(mid0, mid1), key=lambda k: rc[k])
                    peak = max(rc[s:e])
                    left_peak = max(rc[s:min_idx]) if min_idx > s else 0
                    right_peak = max(rc[min_idx + 1 : e]) if min_idx + 1 < e else 0
                    valley_cap = 0.38 if span > 42 else 0.26
                    if (
                        peak > 0
                        and rc[min_idx] <= peak * valley_cap
                        and left_peak >= peak * 0.45
                        and right_peak >= peak * 0.45
                        and (min_idx - s) >= 6
                        and (e - (min_idx + 1)) >= 6
                    ):
                        next_bands.append((s, min_idx))
                        next_bands.append((min_idx + 1, e))
                        changed = True
                        continue
            next_bands.append((s, e))
        queue = next_bands
        if not changed:
            break
    return queue


def _measure_window_headline(
    im: Image.Image,
    wx0: int,
    wx1: int,
    wy0: int = 33,
    wy1: int = 175,
    max_start_x_px: int | None = None,
    min_start_x_px: int | None = None,
) -> dict[str, Any] | None:
    bg_rgb, pol, ink_mask, bg_near_mask = _get_zone_bg_and_masks(im, wx0, wy0, wx1, wy1)
    w = max(1, wx1 - wx0)
    scan_y0 = 4 if wy0 <= 40 else wy0
    rc, _ = msl._row_and_col_counts(ink_mask, wx0, scan_y0, wx1, wy1)
    min_row_px = max(4, int(w * 0.035))
    raw_bands = msl._extract_bands(rc, min_val=min_row_px, min_gap=1, min_span=3)
    bands = _split_merged_bands(rc, raw_bands)

    has_big_illus = any((e - s) * msl.SCALE > 212 for s, e in bands if (scan_y0 + e) > wy0)

    t_lines = []
    for s, e in bands:
        abs_y0 = scan_y0 + s
        abs_y1 = scan_y0 + e
        if abs_y1 <= wy0 + 2 or abs_y0 < 22:
            continue
        h_px = (e - s) * msl.SCALE
        if 24 <= h_px <= 212:
            crop = ink_mask.crop((wx0, abs_y0, wx1, abs_y1))
            bb = crop.getbbox()
            if not bb:
                continue
            x_start_px = (wx0 + bb[0]) * msl.SCALE
            if max_start_x_px is not None and x_start_px > max_start_x_px:
                continue
            if min_start_x_px is not None and x_start_px < min_start_x_px:
                continue
            bw = (bb[2] - bb[0]) * msl.SCALE
            if bw < 88:
                continue
            line_ink = crop.crop(bb)
            den = ImageStat.Stat(line_ink).mean[0] / 255.0
            line_bg = bg_near_mask.crop((wx0 + bb[0], abs_y0, wx0 + bb[2], abs_y1))
            bg_frac = ImageStat.Stat(line_bg).mean[0] / 255.0
            bimodal = min(1.0, den + bg_frac)
            if 0.10 <= den <= 1.00 and bimodal >= 0.65:
                t_lines.append((abs_y0, abs_y1, h_px, bw, den, bimodal, bb))
    if not t_lines:
        return None
    max_h = max(ln[2] for ln in t_lines)
    tall = [ln for ln in t_lines if ln[2] >= max(36, int(max_h * 0.72))]
    if not tall:
        return None
    cluster = [tall[0]]
    for ln in tall[1:]:
        if (ln[0] - cluster[-1][1]) * msl.SCALE <= 72:
            cluster.append(ln)
        else:
            break
    med_h = int(round(statistics.median(ln[2] for ln in cluster)))
    tallest_h = max(ln[2] for ln in cluster)
    line_den = statistics.mean(ln[4] for ln in cluster)
    bimodal_avg = statistics.mean(ln[5] for ln in cluster)
    max_bw = max(ln[3] for ln in cluster)
    cy0 = cluster[0][0]
    cy1 = cluster[-1][1]
    cx0 = wx0 + min(ln[6][0] for ln in cluster)
    cx1 = wx0 + max(ln[6][2] for ln in cluster)
    box_den = ImageStat.Stat(ink_mask.crop((cx0, cy0, cx1, cy1))).mean[0] / 255.0
    return {
        "med_h": med_h,
        "max_h": tallest_h,
        "line_count": len(cluster),
        "box_h": (cy1 - cy0) * msl.SCALE,
        "line_den": line_den,
        "box_den": box_den,
        "bimodal": bimodal_avg,
        "max_bw": max_bw,
        "has_big_illus": has_big_illus,
        "bg_rgb": bg_rgb,
        "pol": pol,
        "y0": cy0 * msl.SCALE,
        "y1": cy1 * msl.SCALE,
        "x0": cx0 * msl.SCALE,
        "x1": cx1 * msl.SCALE,
    }


def _pick_best_headline_pair(
    r_w: Image.Image,
    h_w: Image.Image,
) -> tuple[float, str, dict[str, Any], dict[str, Any]] | None:
    ww, wh = r_w.width, r_w.height
    sx = ww / 480.0
    sy = wh / 270.0
    best: tuple[float, str, dict[str, Any], dict[str, Any]] | None = None
    for wname, x0, x1, y0, y1, w_prio, max_sx, min_sx in _HEADLINE_WINDOWS:
        wx0 = max(2, round(x0 * sx))
        wx1 = min(ww - 2, max(wx0 + 8, round(x1 * sx)))
        wy0 = max(4, round(y0 * sy))
        wy1 = min(wh - 4, max(wy0 + 8, round(y1 * sy)))
        scaled_max_sx = round(max_sx * sx) if max_sx is not None else None
        scaled_min_sx = round(min_sx * sx) if min_sx is not None else None
        rh = _measure_window_headline(r_w, wx0, wx1, wy0, wy1, scaled_max_sx, scaled_min_sx)
        hh = _measure_window_headline(h_w, wx0, wx1, wy0, wy1, scaled_max_sx, scaled_min_sx)
        if not rh or not hh:
            continue
        if abs(rh["y0"] - hh["y0"]) > 170 or abs(rh["x0"] - hh["x0"]) > 140:
            continue
        illus_pen = 0.65 if (hh["has_big_illus"] or rh["has_big_illus"]) else 1.0
        width_factor = 1.0 if min(rh["max_bw"], hh["max_bw"]) >= round(200 * sx) else 0.72
        min_lden = min(rh["line_den"], hh["line_den"])
        den_factor = (min_lden ** 0.65) * (0.68 if min_lden < 0.23 else 1.0)
        pos_prox = 1.0 - (abs(rh["y0"] - hh["y0"]) / 600.0)
        score = (
            (min(rh["med_h"], hh["med_h"]) * 0.6 + rh["med_h"] * 0.4)
            * (hh["bimodal"] ** 1.3)
            * (rh["bimodal"] ** 0.9)
            * den_factor
            * illus_pen
            * width_factor
            * pos_prox
            * w_prio
        )
        if best is None or score > best[0]:
            best = (score, wname, rh, hh)
    return best


def _native_headline_ink_density(
    raw_rgb: Image.Image,
    bg_rgb: tuple[int, int, int],
    pol: str,
    bbox_1920: tuple[int, int, int, int],
    canvas_w: float = 1920.0,
    canvas_h: float = 1080.0,
) -> float:
    x0, y0, x1, y1 = bbox_1920
    sx = raw_rgb.width / float(canvas_w)
    sy = raw_rgb.height / float(canvas_h)
    crop = raw_rgb.crop(
        (
            max(0, int(x0 * sx)),
            max(0, int(y0 * sy)),
            min(raw_rgb.width, int(x1 * sx)),
            min(raw_rgb.height, int(y1 * sy)),
        )
    )
    if crop.width < 4 or crop.height < 4:
        return 0.0
    gray = crop.convert("L")
    bg_l = int(round(msl._luminance(bg_rgb) * 255.0))
    if pol == "light":
        ink_cut = max(20, bg_l - 68)
        lum_mask = gray.point(lambda v: 255 if v < ink_cut else 0)
        return ImageStat.Stat(lum_mask).mean[0] / 255.0
    ink_cut = min(235, bg_l + 68)
    lum_mask = gray.point(lambda v: 255 if v > ink_cut else 0)
    bg_im = Image.new("RGB", crop.size, bg_rgb)
    diff = ImageChops.difference(crop, bg_im)
    r_d, g_d, b_d = diff.split()
    max_d = ImageChops.lighter(ImageChops.lighter(r_d, g_d), b_d)
    chroma_mask = max_d.point(lambda v: 255 if v > 115 else 0)
    mask = ImageChops.lighter(lum_mask, chroma_mask)
    return ImageStat.Stat(mask).mean[0] / 255.0


def find_prompt_file(deck_dir: Path | None, idx: int) -> Path | None:
    if deck_dir is None:
        return None
    for sub in ("prompts", "assets/prompts"):
        pdir = deck_dir / sub
        if not pdir.is_dir():
            continue
        for cand in (f"s{idx}.txt", f"s0{idx}.txt", f"slide{idx}.txt", f"slide-{idx}.txt"):
            if (pdir / cand).is_file():
                return pdir / cand
        if idx == 1:
            covers = sorted(pdir.glob("cover*.txt"))
            if covers:
                return covers[-1]
    return None


def extract_prompt_text_lines(prompt_path: Path) -> list[str]:
    txt = prompt_path.read_text(encoding="utf-8", errors="ignore")
    m = re.search(r"【(?:逐字)?文字[^】]*】(.*?)(?:^[ \t]*【[^】\n]+】|\Z)", txt, re.S | re.M)
    block = m.group(1) if m else txt
    lines: list[str] = []
    for raw in block.splitlines():
        s = raw.strip()
        if not s:
            continue
        if "逐字渲染" in s or "不要多余文字" in s or "每条只出现一次" in s:
            continue
        s = re.sub(r"^[-*•]?\s*(?:\[[^\]]*\]\s*)+", "", s)
        s = re.sub(r"^[-*•]\s*", "", s)
        s = re.sub(r"（[^）]*(?:图标|底板|标识)[^）]*）", "", s)
        s = re.sub(r"^[^\s+]+小图标\s*\+\s*", "", s)
        s = s.strip()
        if s:
            lines.append(s)
    return lines


def extract_html_slide_text_segments(html_path: Path | None, slide_idx: int) -> list[str]:
    if not html_path or not html_path.is_file():
        return []
    txt = html_path.read_text(encoding="utf-8", errors="ignore")
    m = re.search(
        rf"<section[^>]*\bdata-slide=[\"\x27]{slide_idx}[\"\x27][^>]*>(.*?)</section>",
        txt,
        re.S | re.I,
    )
    if not m:
        return []
    sec = m.group(1)
    sec = re.sub(r"<(script|style)\b[^>]*>.*?</\1>", "", sec, flags=re.S | re.I)
    parts = re.split(
        r"</?(?:div|p|h[1-6]|li|tr|td|th|header|footer|section|article|blockquote|br)\b[^>]*>",
        sec,
        flags=re.I,
    )
    segs: list[str] = []
    for part in parts:
        clean = html.unescape(re.sub(r"<[^>]+>", " ", part))
        clean = re.sub(r"\s+", " ", clean).strip()
        if re.sub(r"\s+", "", clean):
            segs.append(clean)
    return segs


def _norm_visible_text(s: str) -> str:
    s = re.sub(r"\s+", "", s)
    return s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")


def evaluate_slide_fidelity(
    slide_idx: int,
    ref_path: Path | None,
    html_shot_path: Path | None,
    html_path: Path | None = None,
    prompt_path: Path | None = None,
    html_text_segments: list[str] | None = None,
) -> dict[str, Any]:
    """Compare one slide's Stage-1 reference draft vs Stage-2 HTML render and prompt text list."""
    issues: list[str] = []
    metrics: dict[str, Any] = {"slide": slide_idx}

    if ref_path and ref_path.is_file() and html_shot_path and html_shot_path.is_file():
        with Image.open(ref_path) as r_raw, Image.open(html_shot_path) as h_raw:
            r_rgb = r_raw.convert("RGB")
            h_rgb = h_raw.convert("RGB")
            canvas_w, canvas_h, _ = msl.resolve_measure_canvas(h_rgb.width, h_rgb.height)
            ww = max(16, canvas_w // msl.SCALE)
            wh = max(16, canvas_h // msl.SCALE)
            r_w = r_rgb.resize((ww, wh), Image.Resampling.BILINEAR)
            h_w = h_rgb.resize((ww, wh), Image.Resampling.BILINEAR)

        # 1. Background mismatch check
        bg_cmp = _compare_slide_backgrounds(r_w, r_rgb, h_w, h_rgb)
        de = bg_cmp["delta_e"]
        r_tex = bg_cmp["ref_texture"]
        h_tex = bg_cmp["html_texture"]
        tex_ratio = round(h_tex / max(1e-6, r_tex), 3) if r_tex > 0 else 1.0
        metrics["background"] = {
            "ref_bg_hex": bg_cmp["ref_bg_hex"],
            "html_bg_hex": bg_cmp["html_bg_hex"],
            "delta_e": de,
            "ref_texture": r_tex,
            "html_texture": h_tex,
            "texture_ratio": tex_ratio,
        }
        if de > BG_DELTA_E_THRESHOLD:
            issues.append(
                f"Slide {slide_idx}: background-mismatch — 背景应为与设计稿一致的底色与纸纹"
                f"（设计稿 {bg_cmp['ref_bg_hex']} vs HTML {bg_cmp['html_bg_hex']}，ΔE={de:.1f}），"
                f"用 bg-plate 或该页净板作 bg_image"
            )
        elif r_tex >= BG_TEXTURE_REF_MIN and (
            h_tex < BG_TEXTURE_HTML_FLAT_MAX or tex_ratio < BG_TEXTURE_RATIO_MIN
        ):
            issues.append(
                f"Slide {slide_idx}: background-mismatch — 背景应为与设计稿一致的纸纹肌理"
                f"（设计稿 texture={r_tex:.2f} vs HTML {h_tex:.2f}），用 bg-plate 或该页净板作 bg_image"
            )

        # 2. Headline scale & ink weight check
        best = _pick_best_headline_pair(r_w, h_w)
        if best:
            _, wname, rh, hh = best
            hr = hh["med_h"] / max(1, rh["med_h"])
            mhr = hh["max_h"] / max(1, rh["max_h"])
            h_ratio = round(min(hr, mhr), 3)
            r_lines = int(rh.get("line_count") or 1)
            h_lines = int(hh.get("line_count") or 1)
            r_box_h = max(1, int(rh.get("box_h") or rh["max_h"]))
            h_box_h = max(1, int(hh.get("box_h") or hh["max_h"]))
            box_h_ratio = round(h_box_h / float(r_box_h), 3)
            # When the reference raster merges a multi-line headline into fewer detected bands than
            # cleanly separated HTML lines of the same total block height, evaluate against total block height
            # rather than falsely comparing 1 HTML line against 2 merged reference lines.
            if h_lines > r_lines and box_h_ratio >= HEADLINE_HEIGHT_RATIO_MIN and h_ratio < HEADLINE_HEIGHT_RATIO_MIN:
                h_ratio = round(min(1.0, box_h_ratio), 3)
            r_box = (rh["x0"], rh["y0"], rh["x1"], rh["y1"])
            h_box = (hh["x0"], hh["y0"], hh["x1"], hh["y1"])
            r_nd = _native_headline_ink_density(r_rgb, rh["bg_rgb"], rh["pol"], r_box, canvas_w=canvas_w, canvas_h=canvas_h)
            h_nd = _native_headline_ink_density(h_rgb, hh["bg_rgb"], hh["pol"], h_box, canvas_w=canvas_w, canvas_h=canvas_h)
            den_ratio = round(h_nd / max(1e-6, r_nd), 3) if r_nd > 0 else 1.0
            est_px = int(min(180, max(32, round(rh["max_h"] * 1.12))))
            metrics["headline"] = {
                "window": wname,
                "ref_height_px": rh["max_h"],
                "html_height_px": hh["max_h"],
                "ref_med_height_px": rh["med_h"],
                "html_med_height_px": hh["med_h"],
                "ref_line_count": r_lines,
                "html_line_count": h_lines,
                "box_height_ratio": box_h_ratio,
                "height_ratio": h_ratio,
                "ref_ink_density": round(r_nd, 4),
                "html_ink_density": round(h_nd, 4),
                "ink_weight_ratio": den_ratio,
                "headline_est_font_px": est_px,
                "bbox": [min(r_box[0], h_box[0]), min(r_box[1], h_box[1]),
                         max(r_box[2], h_box[2]), max(r_box[3], h_box[3])],
            }
            if h_ratio < HEADLINE_HEIGHT_RATIO_MIN:
                pct = int(round(h_ratio * 100))
                issues.append(
                    f"Slide {slide_idx}: headline-scale — 标题高度只有设计稿的 {pct}%"
                    f"（{hh['max_h']}px vs 设计稿 {rh['max_h']}px），"
                    f"按设计稿量出的 headline_px（约 {est_px}px）设置"
                )
            elif den_ratio < HEADLINE_INK_WEIGHT_RATIO_MIN:
                dpct = int(round(den_ratio * 100))
                issues.append(
                    f"Slide {slide_idx}: headline-scale — 标题墨量只有设计稿的 {dpct}%"
                    f"（标题高度 {int(round(h_ratio * 100))}%），"
                    f"按设计稿量出的 headline_px（约 {est_px}px）与粗字重设置"
                )

    # 3. Extra text check against prompts/sN.txt
    if prompt_path and prompt_path.is_file():
        p_lines = extract_prompt_text_lines(prompt_path)
        h_segs = (
            html_text_segments
            if html_text_segments is not None
            else extract_html_slide_text_segments(html_path, slide_idx)
        )
        p_norm = _norm_visible_text("".join(p_lines))
        h_norm = _norm_visible_text("".join(h_segs))
        p_chars = len(p_norm)
        h_chars = len(h_norm)
        text_ratio = round(h_chars / float(p_chars), 3) if p_chars > 0 else 1.0
        metrics["text"] = {
            "prompt_file": prompt_path.name,
            "prompt_chars": p_chars,
            "html_chars": h_chars,
            "char_ratio": text_ratio,
        }
        if p_chars > 0 and h_chars > p_chars * EXTRA_TEXT_RATIO_MAX and (h_chars - p_chars) >= 6:
            extra_segs = [seg for seg in h_segs if _norm_visible_text(seg) not in p_norm]
            extra_preview = (
                " / ".join(extra_segs)[:72]
                if extra_segs
                else h_norm[p_chars : p_chars + 48]
            )
            pct_more = int(round((text_ratio - 1.0) * 100))
            issues.append(
                f"Slide {slide_idx}: extra-text — 多出设计稿没有的文字：{extra_preview}"
                f"（超出 {pct_more}%，HTML {h_chars} 字 vs 设计稿 {p_chars} 字）"
            )

    return {
        "slide": slide_idx,
        "ok": len(issues) == 0,
        "fidelity_issues": issues,
        "metrics": metrics,
    }


def evaluate_deck_fidelity(
    slide_count: int,
    ref_paths: list[Path | None],
    html_shot_paths: list[Path] | dict[int, Path],
    html_path: Path | None = None,
    deck_dir: Path | None = None,
    target_slides: list[int] | None = None,
) -> dict[str, Any]:
    if deck_dir is None and html_path is not None:
        serve_root, _ = _infer_serve_root(html_path, None)
        deck_dir = serve_root
    if isinstance(html_shot_paths, dict):
        shot_by_num = {int(k): v for k, v in html_shot_paths.items()}
    else:
        shot_by_num = {i + 1: p for i, p in enumerate(html_shot_paths)}
    indices = (
        sorted({int(i) for i in target_slides if 1 <= int(i) <= slide_count})
        if target_slides
        else list(range(1, slide_count + 1))
    )
    all_issues: list[str] = []
    slide_reports: list[dict[str, Any]] = []
    for idx in indices:
        rp = ref_paths[idx - 1] if idx - 1 < len(ref_paths) else None
        hp = shot_by_num.get(idx)
        pf = find_prompt_file(deck_dir, idx)
        s_rep = evaluate_slide_fidelity(
            slide_idx=idx,
            ref_path=rp,
            html_shot_path=hp,
            html_path=html_path,
            prompt_path=pf,
        )
        slide_reports.append(s_rep)
        all_issues.extend(s_rep["fidelity_issues"])
    return {
        "ok": len(all_issues) == 0,
        "fidelity_issues": all_issues,
        "slides": slide_reports,
    }


