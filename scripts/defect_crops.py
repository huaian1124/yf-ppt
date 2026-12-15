"""坏页局部特写拼图生成器（Defect Crop Sheet）。

精准兼容两类上游质检报告 schema：
1. deck.first-draft.json（scripts/verify_first_draft.py + scripts/text_review.py）：
   - quality.layout_overlaps（含 bbox_pct [x%, y%, w%, h%] 或 intersection_box）
   - quality.background_risks（含 bbox_pct [x%, y%, w%, h%] 或 bbox [x0, y0, x1, y1]）
   - quality.typography_notes.issues（cjk-widow / num-unit-split / clreq-line-start-punct）
2. audit-report.json（engine/scripts/verify_deck.py）：
   - issue_details（含 bbox: [x0, y0, x1, y1]）
   - html.slides[].contrast_issues（{x, y, w, h}）/ card_overflow_issues（bbox: [x0, y0, x1, y1]）/ background_risks（bbox: [x0, y0, x1, y1]）
"""
from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
from typing import Any


def _find_page_png(render_dir: Path, page: int) -> Path | None:
    for name in (
        f"pptx-s{page}.png", f"pptx-s{page:02d}.png",
        f"html-s{page}.png", f"html-s{page:02d}.png",
        f"s{page:02d}.png", f"slide-{page:02d}.png",
    ):
        cand = render_dir / name
        if cand.is_file():
            return cand
    return None


def _finite(v: Any, default: float) -> float:
    if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(float(v)):
        return default
    return float(v)


def _extract_canvas_size(report: dict[str, Any] | None) -> tuple[float, float]:
    if not isinstance(report, dict):
        return (1920.0, 1080.0)
    canvas = report.get("canvas")
    if isinstance(canvas, dict):
        cw = _finite(canvas.get("width"), 0.0)
        ch = _finite(canvas.get("height"), 0.0)
        if cw > 0 and ch > 0:
            return (cw, ch)
    elif isinstance(canvas, (list, tuple)) and len(canvas) == 2:
        cw = _finite(canvas[0], 0.0)
        ch = _finite(canvas[1], 0.0)
        if cw > 0 and ch > 0:
            return (cw, ch)
    return (1920.0, 1080.0)


def _pick_box_spec(obj: dict[str, Any]) -> tuple[str, Any]:
    """显式标注坐标语义（pct / xyxy / xywh），避免百分比与两点框误判。"""
    if obj.get("bbox_pct") is not None:
        return ("pct", obj["bbox_pct"])
    if obj.get("bbox") is not None:
        return ("xyxy", obj["bbox"])
    for key in ("intersection_box", "box", "region", "rect"):
        if obj.get(key) is not None:
            return ("xywh", obj[key])
    if all(k in obj for k in ("x", "y", "w", "h")):
        return ("xywh", [obj["x"], obj["y"], obj["w"], obj["h"]])
    return ("none", None)


def extract_defect_regions(report: dict[str, Any] | None) -> list[dict[str, Any]]:
    """从 deck.first-draft.json 或 verify_deck audit-report.json 抽取全部可定位缺陷区域。"""
    if not isinstance(report, dict):
        return []
    quality = report.get("quality") if isinstance(report.get("quality"), dict) else report
    defects: list[dict[str, Any]] = []
    seen_keys: set[tuple[Any, ...]] = set()

    def _add(page: int, code: str, label: str, box_kind: str, box: Any) -> None:
        if page <= 0:
            return
        sig = (page, code, label, box_kind, json.dumps(box, sort_keys=True, default=str))
        if sig in seen_keys:
            return
        seen_keys.add(sig)
        defects.append({
            "page": page,
            "code": code,
            "label": label,
            "box_kind": box_kind,
            "box": box,
        })

    for ov in quality.get("layout_overlaps") or []:
        if not isinstance(ov, dict):
            continue
        page = int(_finite(ov.get("page"), 0))
        kind_s, box = _pick_box_spec(ov)
        _add(
            page,
            str(ov.get("kind") or "layout-overlap"),
            f"P{page} · {ov.get('kind', 'overlap')} ({ov.get('shape_a', '')})",
            kind_s,
            box,
        )

    for bg in quality.get("background_risks") or []:
        if not isinstance(bg, dict):
            continue
        page = int(_finite(bg.get("page") or bg.get("slide"), 0))
        kind_s, box = _pick_box_spec(bg)
        tag = bg.get("reason") or bg.get("role") or bg.get("status") or bg.get("level") or "contrast"
        _add(page, "background-risk", f"P{page} · bg-risk ({tag})", kind_s, box)

    typo = quality.get("typography_notes") or {}
    if isinstance(typo, dict):
        for iss in typo.get("issues") or []:
            if not isinstance(iss, dict):
                continue
            code = str(iss.get("code") or "")
            if code not in ("cjk-widow", "num-unit-split", "clreq-line-start-punct"):
                continue
            page = int(_finite(iss.get("page"), 0))
            _add(
                page,
                code,
                f"P{page} · {code}",
                "norm" if code == "cjk-widow" else "none",
                [0.04, 0.04, 0.92, 0.42] if code == "cjk-widow" else None,
            )

    # verify_deck.py audit-report.json：顶层 issue_details 与 html.slides[] 细分缺陷
    for iss in report.get("issue_details") or []:
        if not isinstance(iss, dict):
            continue
        page = int(_finite(iss.get("page"), 0))
        kind_s, box = _pick_box_spec(iss)
        code = str(iss.get("code") or "audit-issue")
        _add(page, code, f"P{page} · {code}", kind_s, box)

    html_sec = report.get("html")
    if isinstance(html_sec, dict):
        for sl in html_sec.get("slides") or []:
            if not isinstance(sl, dict):
                continue
            page = int(_finite(sl.get("slide") or sl.get("page"), 0))
            for hit in sl.get("contrast_issues") or []:
                if isinstance(hit, dict):
                    kind_s, box = _pick_box_spec(hit)
                    _add(page, "low-contrast-text", f"P{page} · low-contrast", kind_s, box)
            for hit in sl.get("card_overflow_issues") or []:
                if isinstance(hit, dict):
                    kind_s, box = _pick_box_spec(hit)
                    _add(page, "text-overflows-card", f"P{page} · card-overflow", kind_s, box)
            for hit in sl.get("background_risks") or []:
                if isinstance(hit, dict):
                    kind_s, box = _pick_box_spec(hit)
                    tag = hit.get("role") or hit.get("status") or "bg-risk"
                    _add(page, "background-risk", f"P{page} · bg-risk ({tag})", kind_s, box)

    return defects


def _resolve_crop_rect(
    box: Any,
    img_w: int,
    img_h: int,
    *,
    box_kind: str = "xywh",
    canvas_w: float = 1920.0,
    canvas_h: float = 1080.0,
) -> tuple[int, int, int, int]:
    """按显式坐标类型映射并安全钳制裁剪框；完全越界或非法框优雅回退整页，杜绝 2x2 角落碎块。"""
    if box is None or box_kind == "none":
        return (0, 0, img_w, img_h)

    if isinstance(box, dict):
        if "x0" in box and "x1" in box:
            x0 = _finite(box.get("x0"), 0.0)
            y0 = _finite(box.get("y0"), 0.0)
            x1 = _finite(box.get("x1"), 0.0)
            y1 = _finite(box.get("y1"), 0.0)
            vals = [x0, y0, x1 - x0, y1 - y0]
            eff_kind = "xywh"
        else:
            x = _finite(box.get("x", box.get("left", 0.0)), 0.0)
            y = _finite(box.get("y", box.get("top", 0.0)), 0.0)
            w = _finite(box.get("w", box.get("width", img_w)), float(img_w))
            h = _finite(box.get("h", box.get("height", img_h)), float(img_h))
            vals = [x, y, w, h]
            eff_kind = box_kind
    elif isinstance(box, (list, tuple)) and len(box) == 4:
        raw = [_finite(v, 0.0) for v in box]
        if box_kind == "xyxy":
            vals = [raw[0], raw[1], raw[2] - raw[0], raw[3] - raw[1]]
            eff_kind = "xywh"
        else:
            vals = raw
            eff_kind = box_kind
    else:
        return (0, 0, img_w, img_h)

    x, y, w, h = vals
    if w <= 0 or h <= 0:
        return (0, 0, img_w, img_h)

    if eff_kind == "pct":
        x0, y0 = (x / 100.0) * img_w, (y / 100.0) * img_h
        bw, bh = (w / 100.0) * img_w, (h / 100.0) * img_h
    elif eff_kind == "norm" or (eff_kind == "xywh" and max(abs(x), abs(y), abs(w), abs(h)) <= 1.05):
        x0, y0 = x * img_w, y * img_h
        bw, bh = w * img_w, h * img_h
    else:
        sx = img_w / max(1.0, float(canvas_w))
        sy = img_h / max(1.0, float(canvas_h))
        x0, y0, bw, bh = x * sx, y * sy, w * sx, h * sy

    # 原始框与画布完全无交集时回退整页，避免钳制出 2x2 角落碎块
    if x0 + bw <= 0 or y0 + bh <= 0 or x0 >= img_w or y0 >= img_h:
        return (0, 0, img_w, img_h)

    pad_x = max(24.0, bw * 0.18)
    pad_y = max(24.0, bh * 0.22)
    l = max(0, min(img_w - 2, int(round(x0 - pad_x))))
    t = max(0, min(img_h - 2, int(round(y0 - pad_y))))
    r = max(l + 2, min(img_w, int(round(x0 + bw + pad_x))))
    b = max(t + 2, min(img_h, int(round(y0 + bh + pad_y))))
    return (l, t, r, b)


def build_defect_crop_sheet(
    render_dir: Path | str,
    report: dict[str, Any] | None,
    out_path: Path | str,
    *,
    max_crops: int = 12,
    tile_w: int = 560,
    tile_h: int = 340,
) -> dict[str, Any]:
    """根据质检报告从页面 PNG 裁剪缺陷区域并拼接成单张审阅拼图。"""
    from PIL import Image, ImageDraw, UnidentifiedImageError

    rdir = Path(render_dir).resolve()
    canvas_w, canvas_h = _extract_canvas_size(report)
    defects = extract_defect_regions(report)[: max(1, min(24, int(max_crops)))]
    if not defects:
        return {"ok": True, "count": 0, "sheet": None, "skipped": 0}

    tiles: list[tuple[str, Any]] = []
    skipped = 0
    banner_h = 38
    img_area_h = max(80, tile_h - banner_h)

    for item in defects:
        png = _find_page_png(rdir, item["page"])
        if png is None:
            skipped += 1
            continue
        try:
            with Image.open(png) as raw:
                rgb = raw.convert("RGB")
                iw, ih = rgb.size
                if iw < 2 or ih < 2:
                    skipped += 1
                    continue
                rect = _resolve_crop_rect(
                    item.get("box"),
                    iw,
                    ih,
                    box_kind=str(item.get("box_kind") or "xywh"),
                    canvas_w=canvas_w,
                    canvas_h=canvas_h,
                )
                crop = rgb.crop(rect)
                crop.thumbnail((tile_w - 16, img_area_h - 16), Image.Resampling.LANCZOS)
                tile = Image.new("RGB", (tile_w, tile_h), (242, 239, 233))
                draw = ImageDraw.Draw(tile)
                draw.rectangle([0, 0, tile_w, banner_h], fill=(32, 29, 26))
                # 仅用 ASCII 安全回退标签防缺中文字体乱码
                safe_lbl = item["label"].encode("ascii", "replace").decode("ascii")[:64]
                draw.text((12, 11), safe_lbl, fill=(246, 242, 234))
                ox = (tile_w - crop.width) // 2
                oy = banner_h + (img_area_h - crop.height) // 2
                tile.paste(crop, (ox, oy))
                draw.rectangle([ox - 1, oy - 1, ox + crop.width, oy + crop.height], outline=(184, 74, 39), width=2)
                tiles.append((item["code"], tile))
        except (UnidentifiedImageError, OSError, Image.DecompressionBombError):
            skipped += 1

    if not tiles:
        return {"ok": True, "count": 0, "sheet": None, "skipped": skipped}

    cols = 2 if len(tiles) >= 2 else 1
    rows = math.ceil(len(tiles) / cols)
    gap = 18
    sheet_w = cols * tile_w + (cols + 1) * gap
    sheet_h = rows * tile_h + (rows + 1) * gap
    sheet = Image.new("RGB", (sheet_w, sheet_h), (226, 223, 217))
    for idx, (_, tile) in enumerate(tiles):
        r_i, c_i = divmod(idx, cols)
        sheet.paste(tile, (gap + c_i * (tile_w + gap), gap + r_i * (tile_h + gap)))

    out_p = Path(out_path).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_p)
    return {"ok": True, "count": len(tiles), "sheet": str(out_p), "skipped": skipped, "size": [sheet_w, sheet_h]}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("render_dir", type=Path, help="已导出的页面 PNG 目录")
    parser.add_argument("--report", type=Path, required=True, help="deck.first-draft.json 或 verify_deck 报告路径")
    parser.add_argument("--out", type=Path, default=None, help="输出拼图路径（默认 <render_dir>/defect-crops.png）")
    args = parser.parse_args(argv)

    rep = json.loads(args.report.read_text(encoding="utf-8-sig"))
    out = args.out or (args.render_dir / "defect-crops.png")
    res = build_defect_crop_sheet(args.render_dir, rep, out)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
