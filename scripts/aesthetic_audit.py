"""检查逐页灰度分布并生成原色与灰度总览。大面积留白需结合文字和图表复核。"""
from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path
from typing import Any

from PIL import Image, ImageOps


def _percentile(hist: list[int], total: int, pct: float) -> int:
    target = total * pct
    acc = 0
    for val, cnt in enumerate(hist):
        acc += cnt
        if acc >= target:
            return val
    return 255


def analyze_slide_image(path: Path) -> dict[str, Any]:
    with Image.open(path) as raw:
        return _stats(path, raw.convert("RGB"))


def _stats(path, rgb):
    # 缩采样到 480 宽同时供灰度分布与轻量 HSV 霓虹扫描复用
    w, h = rgb.size
    small = rgb.resize((480, max(1, round(h * 480 / w))), Image.Resampling.BILINEAR) if w > 480 else rgb
    gray = ImageOps.grayscale(small)
    hist = gray.histogram()
    total = max(1, sum(hist))
    p05 = _percentile(hist, total, 0.05)
    p50 = _percentile(hist, total, 0.50)
    p95 = _percentile(hist, total, 0.95)
    span = p95 - p05
    dark_pct = round(sum(hist[:72]) / total, 3)
    mid_pct = round(sum(hist[72:184]) / total, 3)
    bright_pct = round(sum(hist[184:]) / total, 3)
    polarity = "dark" if p50 < 120 else "light"
    # 轻量 HSV 扫描检测高饱和电青(175°-210°)或蓝紫(250°-315°) AI 霓虹塑料味
    sw, sh = small.size
    hsv_img = (
        small.resize((160, max(1, round(sh * 160 / sw))), Image.Resampling.BILINEAR).convert("HSV")
        if sw > 160
        else small.convert("HSV")
    )
    raw_hsv = hsv_img.tobytes()
    px_cnt = max(1, len(raw_hsv) // 3)
    neon_cnt = 0
    for idx in range(0, len(raw_hsv), 3):
        hv = raw_hsv[idx]
        sv = raw_hsv[idx + 1]
        vv = raw_hsv[idx + 2]
        if sv > 165 and vv > 114 and ((124 <= hv <= 149) or (177 <= hv <= 223)):
            neon_cnt += 1
    neon_pct = round(neon_cnt / px_cnt, 3)
    return {
        "file": path.name,
        "polarity": polarity,
        "p05": p05,
        "p50": p50,
        "p95": p95,
        "gray_span": span,
        "zones": {"dark": dark_pct, "mid": mid_pct, "bright": bright_pct},
        "flat_warning": span < 110,
        "neon_pct": neon_pct,
        "ai_neon_warning": neon_pct >= 0.18,
    }


def audit_render_dir(
    render_dir: Path,
    *,
    write_overviews: bool = True,
    report_path: Path | None = None,
    pptx_path: Path | None = None,
) -> dict[str, Any]:
    pngs = [p for p in render_dir.glob("*.png")
            if not any(tok in p.name.lower() for tok in ("overview", "grayscale", "grid"))
            and not re.fullmatch(r"(?:interactive-\d+x\d+|html-s\d+-bg)\.png", p.name, re.I)]
    pngs.sort(key=lambda p: [int(s) if s.isdecimal() else s.casefold()
                             for s in re.split(r"(\d+)", p.name)])
    if not pngs:
        return {"ok": False, "slides": 0, "warnings": [], "errors": [f"未在 {render_dir} 找到单页渲染 PNG。"]}

    pages = []
    if write_overviews:
        cols = 4 if len(pngs) >= 4 else len(pngs)
        rows = math.ceil(len(pngs) / cols)
        tw, th = 480, 270
        grid = Image.new("RGB", (cols * tw + (cols + 1) * 5, rows * th + (rows + 1) * 5), (24, 24, 28))
    for idx, p in enumerate(pngs):
        with Image.open(p) as im:
            rgb = im.convert("RGB")
        row = _stats(p, rgb)
        pages.append(row)
        if write_overviews:
            r, c = divmod(idx, cols)
            grid.paste(rgb.resize((tw, th), Image.Resampling.LANCZOS), (c * (tw + 5) + 5, r * (th + 5) + 5))
    warnings = [f"第 {i} 页（{row['file']}）灰度跨度 {row['gray_span']}（P05={row['p05']}, P95={row['p95']}）。"
                "请看灰度图核对字与底、相邻系列。大面积留白也会使跨度偏小。"
                for i, row in enumerate(pages, 1) if row["flat_warning"]]
    neon_pages = [row["file"] for row in pages if row.get("ai_neon_warning")]
    max_neon_pct = max((row.get("neon_pct", 0.0) for row in pages), default=0.0)
    for i, row in enumerate(pages, 1):
        if row.get("ai_neon_warning"):
            warnings.append(
                f"第 {i} 页（{row['file']}）高饱和蓝紫/电青霓虹像素占比 {row['neon_pct']:.1%}（>=18%），"
                "疑似 AI 霓虹塑料味，建议改用低饱和高级氛围色板。"
            )

    polarities = [r["polarity"] for r in pages]
    has_rhythm = len(set(polarities)) >= 2 if len(pages) >= 4 else True
    min_span = min(r["gray_span"] for r in pages)
    avg_span = round(sum(r["gray_span"] for r in pages) / len(pages), 1)

    outputs: dict[str, str] = {}
    if write_overviews:
        color_out = render_dir / "overview-color.png"
        gray_out = render_dir / "overview-grayscale.png"
        grid.save(color_out)
        ImageOps.grayscale(grid).save(gray_out)
        outputs = {"color_overview": str(color_out), "grayscale_overview": str(gray_out)}

    pixel_contrast_summary: dict[str, Any] | None = None
    if report_path is not None and report_path.is_file():
        import sys
        scripts_dir = str(Path(__file__).resolve().parent)
        if scripts_dir not in sys.path:
            sys.path.insert(0, scripts_dir)
        from pixel_contrast import _load_risks_from_report, audit_background_risks_pixels

        risks = _load_risks_from_report(report_path)
        pc_res = audit_background_risks_pixels(render_dir, risks, pptx_path=pptx_path)
        pixel_contrast_summary = {
            "total_risks": pc_res["total_risks"],
            "checked": pc_res["checked"],
            "passed": pc_res["passed"],
            "failed": pc_res["failed"],
            "unmeasured": pc_res["unmeasured"],
            "failed_items": [
                {
                    "page": it.get("page"),
                    "shape": it.get("shape"),
                    "text": str(it.get("text") or "")[:36],
                    "min_contrast": it.get("min_contrast"),
                    "threshold": it.get("threshold"),
                }
                for it in pc_res["failed_items"][:10]
            ],
        }
        if pc_res["failed"] > 0:
            bad_refs = ", ".join(
                f"P{it.get('page')}({it.get('shape')}={it.get('min_contrast')}:1)"
                for it in pc_res["failed_items"][:5]
            )
            warnings.append(f"压图/渐晕局部真像素对比度不足（{pc_res['failed']} 处）：{bad_refs}，请加深遮罩或调整字色。")

    result: dict[str, Any] = {
        "ok": True,
        "slides": len(pages),
        "grayscale_summary": {
            "min_span": min_span,
            "avg_span": avg_span,
            "dark_pages": polarities.count("dark"),
            "light_pages": polarities.count("light"),
            "has_polarity_rhythm": has_rhythm,
            # 保留旧字段供既有调用方使用。分位数只能描述全页像素分布。
            "all_clear_hierarchy": not warnings,
            "low_span_pages": [r["file"] for r in pages if r["flat_warning"]],
            "scope": "全页亮度分布，低跨度仅提示复核。局部文字对比和可读性需另验。",
        },
        "ai_neon_warning": bool(neon_pages),
        "neon_pct": max_neon_pct,
        "neon_pages": neon_pages,
        "outputs": outputs,
        "warnings": warnings,
        "pages": pages,
    }
    if pixel_contrast_summary is not None:
        result["pixel_contrast"] = pixel_contrast_summary
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("render_dir", type=Path, help="包含单页 PNG 渲染图的目录")
    parser.add_argument("--no-overviews", action="store_true", help="仅做灰度分层量化分析，不写出拼图")
    parser.add_argument("--report", type=Path, default=None, help="可选：deck.first-draft.json，联动实测压图文字真像素对比度")
    parser.add_argument("--pptx", type=Path, default=None, help="可选：配合 --report 提取精确文本 sRGB 前景色与字号")
    parser.add_argument("--compact", action="store_true", help="输出单行精简摘要，降低上下文 Token 消耗")
    args = parser.parse_args()
    res = audit_render_dir(
        args.render_dir,
        write_overviews=not args.no_overviews,
        report_path=args.report,
        pptx_path=args.pptx,
    )
    if args.compact:
        pages = res.pop("pages", [])
        low = [f"{i}={p['p05']}–{p['p95']}" for i, p in enumerate(pages, 1) if p["flat_warning"]]
        neon = [f"{i}={p['neon_pct']:.0%}" for i, p in enumerate(pages, 1) if p.get("ai_neon_warning")]
        compact_warnings = []
        if low:
            compact_warnings.append("灰度跨度偏小，请复核文字与相邻系列。页序=P05–P95，" + "，".join(low))
        if neon:
            compact_warnings.append("疑似高饱和 AI 霓虹塑料味，建议换低饱和氛围色板。页序=占比，" + "，".join(neon))
        pc = res.get("pixel_contrast")
        if isinstance(pc, dict) and pc.get("failed", 0) > 0:
            compact_warnings.append(f"压图/渐晕真像素对比度不达标 {pc['failed']}/{pc['checked']} 处。")
        res["warnings"] = compact_warnings
        res.setdefault("grayscale_summary", None)
        res.setdefault("outputs", None)
    print(json.dumps(res, ensure_ascii=False, indent=None if args.compact else 2,
                     separators=(",", ":") if args.compact else None))
    raise SystemExit(0 if res["ok"] else 2)


if __name__ == "__main__":
    main()
