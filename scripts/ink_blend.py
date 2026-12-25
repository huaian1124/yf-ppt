#!/usr/bin/env python3
"""yf-ppt v4.10.0 零接缝透明溶图与光环素材引擎（顶层 100% 纯标准库，延迟加载 Pillow）。

彻底解决水墨画、插画、暗夜静景直接叠加在宣纸/深松烟画布上出现“矩形贴纸硬边”的问题，
并提供面向原生 `data-pptx-rot` 真旋转的缺口天仪金环与柔光月华生成：

1. `paper-strip`：浅底水墨/水彩透明抽离（感知亮度 smoothstep Alpha + 高饱和朱砂/青绿保色 + 反预乘去灰雾 + 四边宽幅羽化 + 可选右下角页码净区）
2. `dark-feather`：暗底/深松烟素材无缝羽化（椭圆径向渐晕 + 深黑天空溶底 + 四边 smoothstep Alpha）
3. `edge-feather`：任意底色常规主图的通用四边/椭圆柔和溶边
4. `halo-ring`：程序化生成零硬边羽化光晕（`soft-halo`）与适配 `data-pptx-rot` 真旋转的缺口天仪环（`celestial-ring`）

支持通过 `python -S` 导入全部模式常量、默认参数与纯数学函数，像素读写阶段再延迟导入 Pillow。
"""
from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any

SCHEMA_VERSION = "yf-ink-blend/v1"
BLEND_MODES: tuple[str, ...] = (
    "paper-strip",
    "dark-feather",
    "edge-feather",
    "soft-halo",
    "celestial-ring",
    "subject-cutout",
)


def smoothstep(edge0: float, edge1: float, x: float) -> float:
    """三阶 Hermite 平滑阶跃函数（0→1 零折角过渡）。"""
    if edge1 == edge0:
        return 0.0 if x < edge0 else 1.0
    t = max(0.0, min(1.0, (x - edge0) / (edge1 - edge0)))
    return t * t * (3.0 - 2.0 * t)


def parse_hex_rgb(raw: str, fallback: tuple[int, int, int] = (212, 175, 114)) -> tuple[int, int, int]:
    """解析 3/6 位十六进制颜色为 RGB 三元组。"""
    s = str(raw or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        return fallback
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return fallback


def list_blend_modes() -> list[dict[str, Any]]:
    """返回全部支持的溶图与程序化光环模式元数据（纯标准库，兼容 python -S）。"""
    return [
        {
            "mode": "paper-strip",
            "title": "浅底水墨透明抽离",
            "requires_source": True,
            "description": "将宣纸/浅米底色平滑抽离为 Alpha=0，保留浓淡墨韵与高饱和印章色并执行四边渐进羽化。",
        },
        {
            "mode": "dark-feather",
            "title": "暗夜深底无缝羽化",
            "requires_source": True,
            "description": "将暗夜/深灰素材四周近黑底色通过椭圆渐晕与四边 smoothstep 溶入深色画布，消除黑框接缝。",
        },
        {
            "mode": "edge-feather",
            "title": "通用四边柔和溶边",
            "requires_source": True,
            "description": "对任意底色常规插画或实拍执行可调四边/椭圆柔和 Alpha 羽化。",
        },
        {
            "mode": "soft-halo",
            "title": "羽化月华/柔光晕",
            "requires_source": False,
            "description": "生成中心温润、外缘平滑归零的 RGBA 透明光晕（替代硬边圆形占位）。",
        },
        {
            "mode": "celestial-ring",
            "title": "可旋转缺口天仪环",
            "requires_source": False,
            "description": "生成带 280° 精致缺口与星点的 RGBA 透明金环，专供 data-pptx-rot 原生旋转 Morph 使用。",
        },
        {
            "mode": "subject-cutout",
            "title": "字图穿插前景主体分层",
            "requires_source": True,
            "description": "从纯净天幕/统一底色实景中提取中下部前景建筑/山峰/静物剪影 RGBA，用于 Text-Behind-Subject 三层视差景深。",
        },
    ]


def _require_pil() -> Any:
    try:
        from PIL import Image, ImageDraw
    except ImportError as exc:
        raise RuntimeError("ink_blend.py 像素处理需要 Pillow（PIL），请使用已安装 Pillow 的 Python 运行。") from exc
    return Image, ImageDraw


def _edge_alpha_diagnostics(rgba_img: Any) -> dict[str, int]:
    w, h = rgba_img.size
    if w < 6 or h < 6:
        return {"top": 0, "left": 0, "right": 0, "bottom": 0}
    px = rgba_img.load()
    return {
        "top": max(px[x, 2][3] for x in range(w)),
        "left": max(px[2, y][3] for y in range(h)),
        "right": max(px[w - 3, y][3] for y in range(h)),
        "bottom": max(px[x, h - 3][3] for x in range(h)),
    }


def blend_paper_strip(
    src_path: str | Path,
    dst_path: str | Path,
    *,
    lum_hi: float = 224.0,
    lum_lo: float = 162.0,
    pad_l: int = 96,
    pad_r: int = 78,
    pad_t: int = 78,
    pad_b: int = 96,
    paper_rgb: tuple[int, int, int] = (242, 237, 224),
    clear_br_box: tuple[int, int, int, int] | None = None,
) -> dict[str, Any]:
    """将浅底水墨/手绘资产的纸底平滑抽离为透明通道，同时保留墨色层次与四边羽化。"""
    Image, _ = _require_pil()
    src = Path(src_path)
    dst = Path(dst_path)
    im = Image.open(src).convert("RGB")
    w, h = im.size
    px = im.load()
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    opx = out.load()
    pr, pg, pb = paper_rgb

    for y in range(h):
        ft = smoothstep(0.0, float(pad_t), float(y)) if pad_t > 0 else 1.0
        fb = smoothstep(0.0, float(pad_b), float(h - 1 - y)) if pad_b > 0 else 1.0
        fv = ft * fb
        for x in range(w):
            fl = smoothstep(0.0, float(pad_l), float(x)) if pad_l > 0 else 1.0
            fr = smoothstep(0.0, float(pad_r), float(w - 1 - x)) if pad_r > 0 else 1.0
            fe = fv * fl * fr
            if fe <= 0.002:
                continue
            r, g, b = px[x, y]
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            ink_a = 1.0 - smoothstep(lum_lo, lum_hi, lum)
            sat = max(r, g, b) - min(r, g, b)
            if sat > 28 and lum < lum_hi + 8.0:
                ink_a = max(ink_a, min(1.0, (sat - 20.0) / 55.0))
            a = ink_a * fe
            if clear_br_box is not None:
                bx0, by0, bx1, by1 = clear_br_box
                if x > bx0 and y > by0:
                    cx = 1.0 - smoothstep(float(bx0), float(bx1), float(x))
                    cy = 1.0 - smoothstep(float(by0), float(by1), float(y))
                    a *= max(cx, cy)
            if a <= 0.004:
                continue
            if ink_a < 0.94:
                aa = max(0.08, ink_a)
                nr = max(0, min(255, int(round((r - pr * (1.0 - aa)) / aa))))
                ng = max(0, min(255, int(round((g - pg * (1.0 - aa)) / aa))))
                nb = max(0, min(255, int(round((b - pb * (1.0 - aa)) / aa))))
            else:
                nr, ng, nb = r, g, b
            opx[x, y] = (nr, ng, nb, int(round(max(0.0, min(1.0, a)) * 255)))

    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "paper-strip",
        "src": str(src),
        "dst": str(dst),
        "size": [w, h],
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def blend_dark_feather(
    src_path: str | Path,
    dst_path: str | Path,
    *,
    pad_l: int = 128,
    pad_r: int = 128,
    pad_t: int = 180,
    pad_b: int = 88,
    sky_lum_lo: float = 12.0,
    sky_lum_hi: float = 36.0,
) -> dict[str, Any]:
    """将暗夜/深色背景素材的四边与近黑天空平滑溶入深色画布，杜绝矩形黑框接缝（全分辨率 RGB + 快速平滑 Alpha 掩码）。"""
    Image, _ = _require_pil()
    src = Path(src_path)
    dst = Path(dst_path)
    im = Image.open(src).convert("RGB")
    w, h = im.size
    scale = min(1.0, 640.0 / max(1, w, h))
    mw, mh = max(16, round(w * scale)), max(16, round(h * scale))
    small = im.resize((mw, mh), Image.Resampling.BILINEAR) if scale < 0.99 else im
    spx = small.load()
    pl, pr, pt, pb = pad_l * scale, pad_r * scale, pad_t * scale, pad_b * scale
    mask = Image.new("L", (mw, mh), 0)
    mpx = mask.load()

    for y in range(mh):
        ft = smoothstep(0.0, pt, float(y)) if pt > 0 else 1.0
        fb = smoothstep(0.0, pb, float(mh - 1 - y)) if pb > 0 else 1.0
        fv = ft * fb
        for x in range(mw):
            fl = smoothstep(0.0, pl, float(x)) if pl > 0 else 1.0
            fr = smoothstep(0.0, pr, float(mw - 1 - x)) if pr > 0 else 1.0
            fe = fv * fl * fr
            if fe <= 0.002:
                continue
            r, g, b = spx[x, y]
            lum = 0.299 * r + 0.587 * g + 0.114 * b
            sky_a = smoothstep(sky_lum_lo, sky_lum_hi, lum)
            nx = (x - mw * 0.5) / max(1.0, mw * 0.48)
            ny = (y - mh * 0.56) / max(1.0, mh * 0.48)
            vig = 1.0 - smoothstep(0.86, 1.08, math.hypot(nx, ny))
            base_fe = fe * (0.35 + 0.65 * vig)
            a = base_fe * (0.15 + 0.85 * sky_a) if lum < sky_lum_hi else base_fe
            if a > 0.004:
                mpx[x, y] = int(round(max(0.0, min(1.0, a)) * 255))

    full_mask = mask.resize((w, h), Image.Resampling.BILINEAR) if (mw, mh) != (w, h) else mask
    out = im.convert("RGBA")
    out.putalpha(full_mask)
    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "dark-feather",
        "src": str(src),
        "dst": str(dst),
        "size": [w, h],
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def blend_edge_feather(
    src_path: str | Path,
    dst_path: str | Path,
    *,
    pad_l: int = 80,
    pad_r: int = 80,
    pad_t: int = 80,
    pad_b: int = 80,
    elliptical: bool = False,
) -> dict[str, Any]:
    """对任意底色主图执行通用四边（或椭圆）平滑 Alpha 羽化。"""
    Image, _ = _require_pil()
    src = Path(src_path)
    dst = Path(dst_path)
    im = Image.open(src).convert("RGBA")
    w, h = im.size
    px = im.load()
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    opx = out.load()

    for y in range(h):
        ft = smoothstep(0.0, float(pad_t), float(y)) if pad_t > 0 else 1.0
        fb = smoothstep(0.0, float(pad_b), float(h - 1 - y)) if pad_b > 0 else 1.0
        fv = ft * fb
        for x in range(w):
            fl = smoothstep(0.0, float(pad_l), float(x)) if pad_l > 0 else 1.0
            fr = smoothstep(0.0, float(pad_r), float(w - 1 - x)) if pad_r > 0 else 1.0
            fe = fv * fl * fr
            if elliptical:
                nx = (x - w * 0.5) / max(1.0, w * 0.48)
                ny = (y - h * 0.5) / max(1.0, h * 0.48)
                fe *= 1.0 - smoothstep(0.76, 1.02, math.hypot(nx, ny))
            if fe <= 0.002:
                continue
            r, g, b, oa = px[x, y]
            na = int(round(max(0.0, min(1.0, (oa / 255.0) * fe)) * 255))
            if na > 0:
                opx[x, y] = (r, g, b, na)

    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "edge-feather",
        "src": str(src),
        "dst": str(dst),
        "size": [w, h],
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def generate_soft_halo(
    dst_path: str | Path,
    *,
    size: int = 640,
    core_hex: str = "#F7E7C4",
    halo_hex: str = "#D4AF72",
    core_ratio: float = 0.24,
) -> dict[str, Any]:
    """程序化生成零硬边羽化月华/柔光晕 RGBA PNG（边缘 Alpha 严格归零）。"""
    Image, _ = _require_pil()
    s = max(64, int(size))
    dst = Path(dst_path)
    cr, cg, cb = parse_hex_rgb(core_hex, (247, 231, 196))
    hr, hg, hb = parse_hex_rgb(halo_hex, (212, 175, 114))
    out = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    opx = out.load()
    half = (s - 1) / 2.0
    core_r = max(0.08, min(0.45, float(core_ratio)))

    for y in range(s):
        dy = (y - half) / half
        for x in range(s):
            dx = (x - half) / half
            dist = math.hypot(dx, dy)
            if dist >= 0.98:
                continue
            core_w = 1.0 - smoothstep(core_r * 0.72, core_r * 1.18, dist)
            glow_w = (1.0 - smoothstep(core_r * 0.4, 0.96, dist)) ** 1.65
            alpha = min(1.0, core_w * 0.92 + glow_w * 0.42)
            if alpha <= 0.004:
                continue
            mix = smoothstep(0.0, core_r * 1.4, dist)
            r = int(round(cr + (hr - cr) * mix))
            g = int(round(cg + (hg - cg) * mix))
            b = int(round(cb + (hb - cb) * mix))
            opx[x, y] = (r, g, b, int(round(alpha * 255)))

    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "soft-halo",
        "dst": str(dst),
        "size": [s, s],
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def generate_celestial_ring(
    dst_path: str | Path,
    *,
    size: int = 800,
    accent_hex: str = "#D4AF72",
    sweep_deg: float = 280.0,
    stroke_px: int = 5,
) -> dict[str, Any]:
    """程序化生成带缺口与双星点的 RGBA 天仪环 PNG，专供 data-pptx-rot 原生旋转 Morph 使用。"""
    Image, ImageDraw = _require_pil()
    s = max(128, int(size))
    dst = Path(dst_path)
    ar, ag, ab = parse_hex_rgb(accent_hex, (212, 175, 114))
    out = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    draw = ImageDraw.Draw(out)
    pad = max(18, round(s * 0.055))
    sw = max(2, int(stroke_px))
    # 外缺口主弧（280° 开口保证旋转过程肉眼可见）
    start_a = -50.0
    end_a = start_a + max(120.0, min(330.0, float(sweep_deg)))
    draw.arc([pad, pad, s - pad, s - pad], start=start_a, end=end_a, fill=(ar, ag, ab, 210), width=sw)
    # 内侧纤细伴随弧（增强仪表与天仪质感）
    in_pad = pad + max(12, round(s * 0.025))
    draw.arc(
        [in_pad, in_pad, s - in_pad, s - in_pad],
        start=start_a + 18.0,
        end=end_a - 24.0,
        fill=(ar, ag, ab, 105),
        width=max(1, sw // 2),
    )
    # 弧首星点（旋转视觉锚标）
    cx = cy = s / 2.0
    rad = (s / 2.0) - pad
    theta = math.radians(start_a)
    sx = cx + rad * math.cos(theta)
    sy = cy + rad * math.sin(theta)
    dot_r = max(4, round(sw * 1.45))
    draw.ellipse([sx - dot_r, sy - dot_r, sx + dot_r, sy + dot_r], fill=(ar, ag, ab, 240))

    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "celestial-ring",
        "dst": str(dst),
        "size": [s, s],
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def extract_subject_cutout(
    src_path: str | Path,
    dst_path: str | Path,
    *,
    bg_hex: str | None = None,
    dist_lo: float = 16.0,
    dist_hi: float = 42.0,
    top_clear_ratio: float = 0.24,
    pad_l: int = 48,
    pad_r: int = 48,
    pad_b: int = 24,
) -> dict[str, Any]:
    """提取纯净天幕/统一底色实景中的前景主体剪影 RGBA，用于字图穿插 3 层景深（全分辨率 RGB + 高速抗锯齿掩码）。"""
    Image, _ = _require_pil()
    src = Path(src_path)
    dst = Path(dst_path)
    im = Image.open(src).convert("RGB")
    w, h = im.size
    scale = min(1.0, 720.0 / max(1, w, h))
    mw, mh = max(24, round(w * scale)), max(24, round(h * scale))
    small = im.resize((mw, mh), Image.Resampling.BILINEAR) if scale < 0.99 else im
    spx = small.load()

    if bg_hex:
        br, bg, bb = parse_hex_rgb(bg_hex, (20, 20, 20))
    else:
        samples_r: list[int] = []
        samples_g: list[int] = []
        samples_b: list[int] = []
        step_x = max(1, mw // 40)
        top_h = max(4, int(mh * 0.08))
        step_y = max(1, top_h // 6)
        for y in range(0, top_h, step_y):
            for x in range(0, mw, step_x):
                r, g, b = spx[x, y]
                samples_r.append(r)
                samples_g.append(g)
                samples_b.append(b)
        samples_r.sort()
        samples_g.sort()
        samples_b.sort()
        mid = len(samples_r) // 2
        br, bg, bb = samples_r[mid], samples_g[mid], samples_b[mid]

    top_cut = max(0.0, min(0.55, float(top_clear_ratio))) * mh
    top_fade = max(12.0, mh * 0.08)
    pl, pr, pb = pad_l * scale, pad_r * scale, pad_b * scale

    alpha_grid = [[0.0] * mw for _ in range(mh)]
    for y in range(mh):
        if y < top_cut:
            continue
        ft = smoothstep(top_cut, top_cut + top_fade, float(y))
        fb = smoothstep(0.0, pb, float(mh - 1 - y)) if pb > 0 else 1.0
        fv = ft * fb
        for x in range(mw):
            fl = smoothstep(0.0, pl, float(x)) if pl > 0 else 1.0
            fr = smoothstep(0.0, pr, float(mw - 1 - x)) if pr > 0 else 1.0
            fe = fv * fl * fr
            if fe <= 0.002:
                continue
            r, g, b = spx[x, y]
            dist = math.sqrt((r - br) ** 2 + (g - bg) ** 2 + (b - bb) ** 2)
            a = smoothstep(dist_lo, dist_hi, dist) * fe
            if a > 0.005:
                alpha_grid[y][x] = a

    mask = Image.new("L", (mw, mh), 0)
    mpx = mask.load()
    fg_pixels = 0
    for y in range(1, mh - 1):
        row_u = alpha_grid[y - 1]
        row_c = alpha_grid[y]
        row_d = alpha_grid[y + 1]
        for x in range(1, mw - 1):
            c = row_c[x]
            if c <= 0.002 and row_u[x] <= 0.002 and row_d[x] <= 0.002:
                continue
            avg = (
                row_u[x - 1] + row_u[x] + row_u[x + 1]
                + row_c[x - 1] + c * 2.0 + row_c[x + 1]
                + row_d[x - 1] + row_d[x] + row_d[x + 1]
            ) / 10.0
            if avg <= 0.01:
                continue
            ia = int(round(max(0.0, min(1.0, avg)) * 255))
            if ia >= 128:
                fg_pixels += 1
            mpx[x, y] = ia

    full_mask = mask.resize((w, h), Image.Resampling.BILINEAR) if (mw, mh) != (w, h) else mask
    out = im.convert("RGBA")
    out.putalpha(full_mask)
    dst.parent.mkdir(parents=True, exist_ok=True)
    out.save(dst, "PNG", optimize=True)
    return {
        "ok": True,
        "schema": SCHEMA_VERSION,
        "mode": "subject-cutout",
        "src": str(src),
        "dst": str(dst),
        "size": [w, h],
        "bg_ref_rgb": [br, bg, bb],
        "fg_coverage_ratio": round(fg_pixels / max(1, mw * mh), 4),
        "edge_alpha_max": _edge_alpha_diagnostics(out),
    }


def _build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="ink_blend.py", description="yf-ppt v4.10.0 零接缝透明溶图与天仪环素材工具")
    p.add_argument("--list", action="store_true", help="输出全部支持的溶图与光环模式 JSON")
    p.add_argument("--mode", choices=BLEND_MODES, help="处理或生成模式")
    p.add_argument("--src", type=Path, help="源图片路径（溶图模式必填）")
    p.add_argument("--dst", type=Path, help="输出 RGBA PNG 路径")
    p.add_argument("--pad", type=int, default=96, help="四边默认羽化像素（默认 96）")
    p.add_argument("--size", type=int, default=800, help="光环/月晕生成边长（默认 800）")
    p.add_argument("--color", type=str, default="#D4AF72", help="光环主色 Hex（默认 #D4AF72）")
    p.add_argument("--elliptical", action="store_true", help="edge-feather 模式下叠加椭圆渐晕")
    return p


def main(argv: list[str] | None = None) -> int:
    parser = _build_arg_parser()
    args = parser.parse_args(argv)
    if args.list:
        print(json.dumps(list_blend_modes(), ensure_ascii=False, indent=2))
        return 0
    if not args.mode or not args.dst:
        parser.print_help(sys.stderr)
        return 1
    if args.mode in ("paper-strip", "dark-feather", "edge-feather", "subject-cutout") and not args.src:
        print(json.dumps({"ok": False, "error": f"模式 {args.mode} 需要 --src 参数"}, ensure_ascii=False), file=sys.stderr)
        return 1

    if args.mode == "paper-strip":
        res = blend_paper_strip(args.src, args.dst, pad_l=args.pad, pad_r=args.pad, pad_t=args.pad, pad_b=args.pad)
    elif args.mode == "dark-feather":
        res = blend_dark_feather(args.src, args.dst, pad_l=args.pad, pad_r=args.pad, pad_t=int(args.pad * 1.4), pad_b=args.pad)
    elif args.mode == "edge-feather":
        res = blend_edge_feather(args.src, args.dst, pad_l=args.pad, pad_r=args.pad, pad_t=args.pad, pad_b=args.pad, elliptical=args.elliptical)
    elif args.mode == "subject-cutout":
        res = extract_subject_cutout(args.src, args.dst, pad_l=args.pad // 2, pad_r=args.pad // 2)
    elif args.mode == "soft-halo":
        res = generate_soft_halo(args.dst, size=args.size, halo_hex=args.color)
    else:
        res = generate_celestial_ring(args.dst, size=args.size, accent_hex=args.color)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
