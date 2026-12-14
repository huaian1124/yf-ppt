"""yf-PPT 统一原生 OOXML 动效原语库（与 first-draft / group_report 无缝集成，1080p 120fps 友好）。"""
from __future__ import annotations

from io import BytesIO
import sys
from pathlib import Path
from typing import Any

# 顶层仅导入纯标准库 palette（延迟加载 .ooxml），确保 python -S 网页构建读取主题配色零 PIL/pptx 依赖
from .palette import build_aesthetic_palette, load_deck_palette

_OOXML_EXPORTS = frozenset({
    "_as_display_text",
    "add_accordion_deck",
    "add_bg_dim",
    "add_capsule_wave",
    "add_cinema_curtain",
    "add_decision_action_finale",
    "add_defense_anchor_finale",
    "add_depth_rail",
    "add_folding_fan_blades",
    "add_gradient_scrim",
    "add_open_orbit_ring",
    "add_parallax_frame",
    "add_parallax_pair",
    "add_petal_bloom_mask",
    "add_quad_split_ring",
    "add_ribbon_bar",
    "add_stage_anchor",
    "add_visual_essay_finale",
    "add_wheel_anchor",
    "build_edge_rotor_png",
    "build_optical_lens_png",
    "build_sunburst_png",
    "infer_finale_mode",
    "place_z",
    "px",
    "set_alpha_mod",
    "set_bookend_blinds_transition",
    "set_outer_shadow",
})


def __getattr__(name: str) -> Any:
    if name in _OOXML_EXPORTS:
        from . import ooxml

        return getattr(ooxml, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")

# 四层差速逆旋角表（全部落在 PowerPoint Morph 最短路径 [-180°, +180°] 内，起止皆 90° 整数倍无缝归位）
APERTURE_DIFF_SPINS = (0.0, -90.0, 90.0, -180.0)


def _resolve_asset(deck_dir: Path, rel: str) -> Path:
    path = (deck_dir / rel).resolve()
    if not path.is_file():
        raise ValueError(f"motion_layers 找不到素材文件：{rel}")
    return path


def collect_motion_layer_asset_paths(meta: dict[str, Any], deck_dir: Path) -> list[tuple[str, Path]]:
    """汇总所有 motion_layers 实际引用的本地图片素材路径（去重保序），供输入摘要校验。"""
    seen: set[str] = set()
    collected: list[tuple[str, Path]] = []
    base = deck_dir.resolve()
    for entry in meta.get("slides") or []:
        for layer in entry.get("motion_layers") or []:
            if not isinstance(layer, dict):
                continue
            raw_refs: list[str] = []
            for key in ("image", "bg_image", "subject_image", "zoom_image"):
                val = layer.get(key)
                if isinstance(val, str) and val.strip():
                    raw_refs.append(val.strip())
            imgs = layer.get("images")
            if isinstance(imgs, list):
                for val in imgs:
                    if isinstance(val, str) and val.strip():
                        raw_refs.append(val.strip())
            for rel in raw_refs:
                resolved = (base / rel).resolve()
                try:
                    norm_key = resolved.relative_to(base).as_posix()
                except ValueError:
                    norm_key = str(resolved)
                if norm_key not in seen:
                    seen.add(norm_key)
                    collected.append((norm_key, resolved))
    return collected


def apply_aperture_rings(slide: Any, layer: dict[str, Any], canvas: tuple[float, float],
                         behind_cursor: list[int], *, shadow_tint: str = "071324") -> list[Any]:
    """注入 4 层平行十字谐波光圈（locked / expanded / directory / closing 四态联动）。"""
    from .ooxml import add_quad_split_ring, set_outer_shadow

    mode = str(layer.get("mode") or "expanded").strip().lower()
    use_bg = bool(layer.get("use_bg_fill", True))
    fill_hex = layer.get("fill")
    fill_alpha = float(layer.get("fill_alpha", 1.0))
    shadow = layer.get("shadow", "deep-slot")
    tint = str(layer.get("shadow_tint") or shadow_tint)
    z = layer.get("z", "behind")
    prefix = str(layer.get("prefix") or "!!ring_")
    slit = float(layer.get("slit_ratio", 0.055))
    r_in = float(layer.get("r_in_ratio", 0.52))
    created: list[Any] = []

    if mode == "directory":
        # 四环横排等距目录（Z 轴保持外大压内小同序：!!ring_4 在最前、!!ring_1 在最底，保证叠瓦展开不穿模）
        xs = layer.get("xs") or [312, 744, 1176, 1608]
        cy = float(layer.get("cy", 530))
        d = float(layer.get("diameter", 316))
        rots = layer.get("rots") or [0.0, 0.0, 0.0, 0.0]
        # 按 ring_1..ring_4 升序添加（ring_4 最后加入 = Z 轴最上层，与同心态一致）
        for idx in range(4):
            sh = add_quad_split_ring(
                slide, float(xs[idx]), cy, d,
                r_in_ratio=r_in, slit_ratio=slit, rot_deg=float(rots[idx]),
                name=f"{prefix}{idx + 1}", use_bg_fill=use_bg, fill_hex=fill_hex,
                fill_alpha=fill_alpha, shadow=shadow, z=z, behind_cursor=behind_cursor,
            )
            if shadow:
                set_outer_shadow(sh, shadow, tint_hex=tint)
            created.append(sh)
        return created

    cx = float(layer.get("cx", canvas[0] * 0.5))
    cy = float(layer.get("cy", canvas[1] * 0.5))
    # 默认控制最大外径 <= 94% 画高，防 useBgFill 超 16:9 画布裁切穿帮
    outer_d = float(layer.get("outer_d", 760 if mode == "locked" else 940))
    ratios = layer.get("ratios") or (0.34, 0.54, 0.76, 1.0)
    if mode in ("locked", "closing"):
        rots = layer.get("rots") or list(APERTURE_DIFF_SPINS)
    else:
        rots = layer.get("rots") or [0.0, 0.0, 0.0, 0.0]

    # 严格按 ring_1 (最内/Z最底) → ring_4 (最外/Z最顶) 顺序压入，制造深井阶梯与叠瓦层次
    for idx in range(4):
        d = outer_d * float(ratios[idx])
        sh = add_quad_split_ring(
            slide, cx, cy, d,
            r_in_ratio=r_in, slit_ratio=slit, rot_deg=float(rots[idx]),
            name=f"{prefix}{idx + 1}", use_bg_fill=use_bg, fill_hex=fill_hex,
            fill_alpha=fill_alpha, shadow=shadow, z=z, behind_cursor=behind_cursor,
        )
        if shadow:
            set_outer_shadow(sh, shadow, tint_hex=tint)
        created.append(sh)
    return created


def apply_edge_rotor(slide: Any, layer: dict[str, Any], canvas: tuple[float, float],
                     deck_dir: Path, cache: dict[str, bytes], behind_cursor: list[int],
                     *, shadow_tint: str = "1A1410", default_accent: str = "B84A27", default_hub: str = "151311") -> Any:
    """注入右/左缘「22% 展翼章节拨轮 ↔ 6% 正文极窄弧轨」双态礼让导航轮盘。"""
    from .ooxml import build_edge_rotor_png, place_z, px, set_alpha_mod, set_outer_shadow

    imgs = [_resolve_asset(deck_dir, rel) for rel in layer["images"]]
    state = str(layer.get("state", "wing")).strip().lower()
    side = str(layer.get("side", "right")).strip().lower()
    step = float(layer.get("step", 0))
    sector_deg = 360.0 / max(2, min(6, len(imgs)))
    rot = float(layer.get("rot", step * sector_deg))
    d = float(layer.get("diameter", 980 if state == "wing" else 880))
    cy = float(layer.get("cy", canvas[1] * 0.5))
    if side == "left":
        cx = float(layer.get("cx", -d * 0.08 if state == "wing" else -d * 0.37))
    else:
        cx = float(layer.get("cx", canvas[0] + d * 0.08 if state == "wing" else canvas[0] + d * 0.37))

    accent = str(layer.get("accent") or default_accent).lstrip("#")
    hub = str(layer.get("hub") or default_hub).lstrip("#")
    res = int(layer.get("res", 880))
    quantize = bool(layer.get("quantize", True))
    key = f"rotor:{'|'.join(str(p) for p in imgs)}:{accent}:{hub}:{res}:{int(quantize)}"
    if key not in cache:
        cache[key] = build_edge_rotor_png(imgs, size=res, accent_hex=accent, hub_hex=hub, quantize=quantize)

    pic = slide.shapes.add_picture(BytesIO(cache[key]), px(cx - d / 2.0), px(cy - d / 2.0), px(d), px(d))
    pic.name = str(layer.get("name") or "!!rotor-wheel")
    pic.rotation = rot % 360.0
    alpha = float(layer.get("alpha", 1.0 if state == "wing" else 0.72))
    if alpha < 0.995:
        set_alpha_mod(pic, alpha)
    default_shdw = None if state == "rail" else "lens-soft"
    shdw = layer.get("shadow", default_shdw) if "shadow" in layer else default_shdw
    set_outer_shadow(pic, shdw, tint_hex=str(layer.get("shadow_tint") or shadow_tint))
    place_z(slide, pic, layer.get("z", "behind"), behind_cursor=behind_cursor)
    return pic


def apply_optical_lens(slide: Any, layer: dict[str, Any], deck_dir: Path,
                       cache: dict[str, bytes], behind_cursor: list[int],
                       *, shadow_tint: str = "1A1410", default_accent: str = "B84A27") -> Any:
    """注入带曲边投影与偏移折射的光学弧镜/圆镜切片。"""
    from .ooxml import build_optical_lens_png, place_z, px, set_alpha_mod, set_outer_shadow

    img_path = _resolve_asset(deck_dir, layer["image"])
    shape_kind = str(layer.get("shape", "circle")).strip().lower()
    ring_hex = str(layer.get("ring_color") or default_accent).lstrip("#")
    w, h = float(layer["w"]), float(layer["h"])
    out_scale = float(layer.get("output_scale", 1.5))
    key = f"lens:{img_path}:{shape_kind}:{ring_hex}:{round(w)}x{round(h)}:{out_scale:.2f}"
    if key not in cache:
        crop_off = tuple(layer.get("crop_offset", (0.58, 0.46)))
        cache[key] = build_optical_lens_png(
            img_path, (max(120, min(1200, round(w))), max(120, min(1200, round(h)))),
            shape=shape_kind, crop_offset=(float(crop_off[0]), float(crop_off[1])),
            ring_hex=ring_hex, output_scale=out_scale,
        )
    pic = slide.shapes.add_picture(BytesIO(cache[key]), px(layer["x"]), px(layer["y"]), px(w), px(h))
    pic.name = str(layer.get("name") or "!!lens-arc")
    if "rot" in layer:
        pic.rotation = float(layer["rot"]) % 360.0
    if "alpha" in layer and float(layer["alpha"]) < 0.995:
        set_alpha_mod(pic, float(layer["alpha"]))
    set_outer_shadow(pic, layer.get("shadow", "lens-soft"), tint_hex=str(layer.get("shadow_tint") or shadow_tint))
    place_z(slide, pic, layer.get("z", "behind"), behind_cursor=behind_cursor)
    return pic


def apply_sunburst(slide: Any, layer: dict[str, Any], cache: dict[str, bytes],
                   behind_cursor: list[int]) -> Any:
    """注入程序化透明放射光束盘（用于章节爆发与微光氛围）。"""
    from .ooxml import build_sunburst_png, place_z, px, set_alpha_mod, set_outer_shadow

    color_hex = str(layer.get("color", "F59E0B"))
    rays = int(layer.get("rays", 18))
    key = f"sunburst:{color_hex}:{rays}"
    if key not in cache:
        cache[key] = build_sunburst_png(960, color_hex=color_hex, rays=rays)
    d = float(layer.get("d", 1100))
    cx, cy = float(layer.get("cx", 960)), float(layer.get("cy", 540))
    pic = slide.shapes.add_picture(BytesIO(cache[key]), px(cx - d / 2.0), px(cy - d / 2.0), px(d), px(d))
    pic.name = str(layer.get("name") or "!!sunburst")
    pic.rotation = float(layer.get("rot", 0.0)) % 360.0
    if "alpha" in layer and float(layer["alpha"]) < 0.995:
        set_alpha_mod(pic, float(layer["alpha"]))
    set_outer_shadow(pic, None)
    place_z(slide, pic, layer.get("z", "behind"), behind_cursor=behind_cursor)
    return pic


def apply_deck_motion_layers(pptx: Any, meta: dict[str, Any], deck_dir: Path) -> int:
    """在 add_editable_details 阶段，按 yf-deck.json 每页声明的 motion_layers 注入原生 OOXML 动效层。"""
    from .ooxml import (
        _as_display_text,
        add_accordion_deck,
        add_bg_dim,
        add_capsule_wave,
        add_cinema_curtain,
        add_decision_action_finale,
        add_defense_anchor_finale,
        add_depth_rail,
        add_folding_fan_blades,
        add_gradient_scrim,
        add_open_orbit_ring,
        add_parallax_frame,
        add_parallax_pair,
        add_petal_bloom_mask,
        add_ribbon_bar,
        add_stage_anchor,
        add_visual_essay_finale,
        add_wheel_anchor,
        infer_finale_mode,
        set_bookend_blinds_transition,
        set_outer_shadow,
    )

    canvas = tuple(meta.get("canvas") or (1920, 1080))
    # 自动按项目主题推导 OKLCH 定制色与环境染色阴影（支持 meta/entry/layer 三级覆盖，零 Tailwind 默认色）
    deck_pal = load_deck_palette(deck_dir)
    base_tint = str(meta.get("shadow_tint") or deck_pal["shadow_tint"])
    pal_accent = deck_pal["accent"].lstrip("#")
    pal_dark = deck_pal["neutral_scale"]["950"].lstrip("#")
    pal_rim = deck_pal["neutral_scale"]["300"].lstrip("#")
    pal_surface = deck_pal["surfaces"]["surface_2"].lstrip("#")
    pal_border = deck_pal["semantic"]["border_subtle"].lstrip("#")
    pal_ink = deck_pal["semantic"]["text_primary"].lstrip("#")
    pal_sub = deck_pal["semantic"]["text_secondary"].lstrip("#")
    cache: dict[str, bytes] = {}
    injected = 0
    recent_turns = []
    for page_no, (slide, entry) in enumerate(zip(pptx.slides, meta.get("slides") or []), 1):
        layers = entry.get("motion_layers") or []
        if not layers:
            continue
        slide_tint = str(entry.get("shadow_tint") or base_tint)
        behind_cursor = [-1]
        for layer in layers:
            layer_tint = str(layer.get("shadow_tint") or slide_tint)
            kind = str(layer.get("type") or "").strip().lower()
            if kind == "page_turn":
                from .turns import add_turn
                selected, count = add_turn(pptx, page_no-1, {"ink": pal_ink, "paper": pal_surface,
                                            "accent": pal_accent, **layer}, canvas, recent_turns)
                recent_turns.append(selected)
                injected += count
            elif kind == "bg_dim":
                add_bg_dim(
                    slide, canvas,
                    color_hex=str(layer.get("color") or pal_dark),
                    alpha=float(layer.get("alpha", 0.34)),
                    name=str(layer.get("name") or "!!bg-dim"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += 1
            elif kind == "aperture_rings":
                injected += len(apply_aperture_rings(slide, layer, canvas, behind_cursor, shadow_tint=layer_tint))
            elif kind == "edge_rotor":
                apply_edge_rotor(
                    slide, layer, canvas, deck_dir, cache, behind_cursor,
                    shadow_tint=layer_tint, default_accent=pal_accent, default_hub=pal_dark,
                )
                injected += 1
            elif kind == "orbit_ring":
                add_open_orbit_ring(
                    slide, float(layer["cx"]), float(layer["cy"]), float(layer["d"]),
                    start_deg=float(layer.get("start_deg", -40.0)),
                    sweep_deg=float(layer.get("sweep_deg", 250.0)),
                    thickness=float(layer.get("thickness", 0.028)),
                    rot_deg=float(layer.get("rot", 0.0)),
                    color_hex=str(layer.get("color") or pal_accent),
                    alpha=float(layer.get("alpha", 0.92)),
                    stroke_pt=float(layer.get("stroke_pt", 0.0)),
                    name=str(layer.get("name") or "!!orbit-cring"),
                    z=layer.get("z", "front"), behind_cursor=behind_cursor,
                )
                injected += 1
            elif kind == "optical_lens":
                apply_optical_lens(
                    slide, layer, deck_dir, cache, behind_cursor,
                    shadow_tint=layer_tint, default_accent=pal_accent,
                )
                injected += 1
            elif kind == "gradient_scrim":
                span = float(layer.get("span", 0.58))
                direction = str(layer.get("direction", "left")).strip().lower()
                if "bounds" in layer:
                    bounds = tuple(float(v) for v in layer["bounds"])
                elif direction == "right":
                    w = canvas[0] * span
                    bounds = (canvas[0] - w, 0.0, w, float(canvas[1]))
                elif direction == "bottom":
                    h = canvas[1] * span
                    bounds = (0.0, canvas[1] - h, float(canvas[0]), h)
                else:
                    bounds = (0.0, 0.0, canvas[0] * span, float(canvas[1]))
                add_gradient_scrim(
                    slide, bounds,
                    color_hex=str(layer.get("color", "070D14")),
                    peak_alpha=float(layer.get("alpha", 0.62)),
                    mid_alpha=layer.get("mid_alpha"),
                    direction=direction,
                    name=str(layer.get("name") or "!!closing-scrim"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += 1
            elif kind == "sunburst":
                apply_sunburst(slide, layer, cache, behind_cursor)
                injected += 1
            elif kind == "petal_bloom":
                add_petal_bloom_mask(
                    slide, canvas,
                    mode=str(layer.get("mode", "morph")),
                    state=str(layer.get("state", "closed")),
                    cx=layer.get("cx"), cy=layer.get("cy"),
                    color_hex=str(layer.get("color", "070D14")),
                    alpha=layer.get("alpha"),
                    hole_ratio=float(layer.get("hole_ratio", 0.145)),
                    rot_deg=layer.get("rot"),
                    scale=layer.get("scale"),
                    spin_deg=float(layer.get("spin_deg", 180.0)),
                    dur_ms=int(layer.get("dur_ms", 1800)),
                    fade_delay_ms=int(layer.get("fade_delay_ms", 500)),
                    fade_dur_ms=int(layer.get("fade_dur_ms", 1000)),
                    name=str(layer.get("name") or "!!petal-mask"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += 1
            elif kind == "folding_fan":
                created = add_folding_fan_blades(
                    slide, canvas,
                    state=str(layer.get("state", "open")),
                    corner=str(layer.get("corner", "bottom_right")),
                    blades=int(layer.get("blades", 7)),
                    radius=layer.get("radius"),
                    blade_deg=float(layer.get("blade_deg", 20.0)),
                    step_deg=layer.get("step_deg"),
                    cx=layer.get("cx"), cy=layer.get("cy"),
                    start_rot=layer.get("start_rot"),
                    folded_rot=layer.get("folded_rot"),
                    use_bg_fill=bool(layer.get("use_bg_fill", True)),
                    fill_hex=layer.get("fill"),
                    fill_alpha=float(layer.get("fill_alpha", 0.85)),
                    rim_hex=layer.get("rim_color") or pal_rim,
                    rim_alpha=float(layer.get("rim_alpha", 0.24)),
                    rim_pt=float(layer.get("rim_pt", 0.9)),
                    shadow=layer.get("shadow", "fan-fold"),
                    prefix=str(layer.get("prefix") or "!!fan_a_"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                if str(layer.get("state", "open")).strip().lower() != "folded" and layer.get("shadow", "fan-fold"):
                    for sh in created:
                        set_outer_shadow(sh, layer.get("shadow", "fan-fold"), tint_hex=layer_tint)
                injected += len(created)
            elif kind == "cinema_curtain":
                zimg = _resolve_asset(deck_dir, layer["zoom_image"]) if layer.get("zoom_image") else None
                created = add_cinema_curtain(
                    slide, canvas,
                    mode=str(layer.get("mode", "single_slide")),
                    state=str(layer.get("state", "closed")),
                    color_hex=str(layer.get("color", "05090F")),
                    bar_ratio=float(layer.get("bar_ratio", 0.16)),
                    dur_ms=int(layer.get("dur_ms", 1400)),
                    zoom_image=zimg,
                    zoom_scale=float(layer.get("zoom_scale", 1.14)),
                    zoom_dur_ms=int(layer.get("zoom_dur_ms", 7500)),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += len(created)
            elif kind == "capsule_wave":
                created = add_capsule_wave(
                    slide, layer["rects"],
                    use_bg_fill=bool(layer.get("use_bg_fill", True)),
                    fill_hex=layer.get("fill"),
                    fill_alpha=float(layer.get("fill_alpha", 0.28)),
                    stroke_hex=layer.get("stroke"),
                    stroke_pt=float(layer.get("stroke_pt", 0.0)),
                    shadow=layer.get("shadow", "lens-soft"),
                    prefix=str(layer.get("prefix") or "!!capsule-"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                if layer.get("shadow", "lens-soft"):
                    for sh in created:
                        set_outer_shadow(sh, layer.get("shadow", "lens-soft"), tint_hex=layer_tint)
                injected += len(created)
            elif kind == "wheel_anchor":
                created = add_wheel_anchor(
                    slide, canvas,
                    state=str(layer.get("state", "left")),
                    cx=layer.get("cx"), cy=layer.get("cy"),
                    diameter=layer.get("diameter"),
                    rot_deg=float(layer.get("rot", 0.0)),
                    use_bg_fill=bool(layer.get("use_bg_fill", True)),
                    hub_color=str(layer.get("hub_color") or pal_dark),
                    hub_ratio=float(layer.get("hub_ratio", 0.42)),
                    accent_hex=str(layer.get("accent") or pal_accent),
                    prefix=str(layer.get("prefix") or "!!wheel-"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                if len(created) >= 2:
                    set_outer_shadow(created[0], "lens-soft", tint_hex=layer_tint)
                    set_outer_shadow(created[1], "deep-slot", tint_hex=layer_tint)
                injected += len(created)
            elif kind == "ribbon_bar":
                b = tuple(float(v) for v in layer["bounds"])
                add_ribbon_bar(
                    slide, b,
                    color_hex=str(layer.get("color", "FFFFFF")),
                    peak_alpha=float(layer.get("alpha", 0.20)),
                    name=str(layer.get("name") or "!!ribbon-bar"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += 1
            elif kind == "bookend_blinds":
                set_bookend_blinds_transition(
                    slide,
                    direction=str(layer.get("dir", "vert")),
                    dur_ms=int(layer.get("dur_ms", 1100)),
                )
                injected += 1
            elif kind == "depth_rail":
                created = add_depth_rail(
                    slide, canvas,
                    side=str(layer.get("side", "left")),
                    mode=str(layer.get("mode", "depth")),
                    level=str(layer.get("level", "hub")),
                    progress=float(layer.get("progress", 0.0)),
                    x=layer.get("x"), y_top=layer.get("y_top"), y_bottom=layer.get("y_bottom"),
                    line_color=str(layer.get("line_color") or pal_rim),
                    dot_color=str(layer.get("dot_color") or pal_accent),
                    line_alpha=float(layer.get("line_alpha", 0.55)),
                    dot_size=float(layer.get("dot_size", 18.0)),
                    prefix=str(layer.get("prefix") or "!!rail-"),
                    z=layer.get("z", "front"), behind_cursor=behind_cursor,
                )
                injected += len(created)
            elif kind == "stage_anchor":
                img_path = _resolve_asset(deck_dir, layer["image"])
                b_raw = layer.get("bounds")
                created = add_stage_anchor(
                    slide, canvas, img_path,
                    state=str(layer.get("state", "stage")),
                    corner=str(layer.get("corner", "bottom_right")),
                    bounds=tuple(float(v) for v in b_raw) if b_raw is not None else None,
                    aspect_mode=str(layer.get("aspect_mode", "contain")),
                    scrim_alpha=float(layer.get("scrim_alpha", 0.0)),
                    scrim_color=str(layer.get("scrim_color") or pal_dark),
                    scrim_direction=str(layer.get("scrim_direction", "top")),
                    name=str(layer.get("name") or "!!stage-visual"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor, cache=cache,
                )
                injected += len(created)
            elif kind == "accordion_deck":
                area_raw = layer.get("area")
                created = add_accordion_deck(
                    slide, canvas,
                    state=str(layer.get("state", "open")),
                    side=str(layer.get("side", "right")),
                    count=int(layer.get("count", 3)),
                    cards=layer.get("cards"),
                    area=tuple(float(v) for v in area_raw) if area_raw is not None else None,
                    gap=float(layer.get("gap", 22.0)),
                    radius=float(layer.get("radius", 0.08)),
                    fill_hex=str(layer.get("fill") or pal_surface),
                    border_hex=str(layer.get("border") or pal_border),
                    title_color=str(layer.get("title_color") or pal_ink),
                    body_color=str(layer.get("body_color") or pal_sub),
                    shadow=layer.get("shadow", None),
                    shadow_tint=layer_tint,
                    prefix=str(layer.get("prefix") or "!!acc-card-"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor,
                )
                injected += len(created)
            elif kind == "parallax_frame":
                img_path = _resolve_asset(deck_dir, layer["image"])
                created = add_parallax_frame(
                    slide, canvas, img_path,
                    state=str(layer.get("state", "full")),
                    frame_margin=float(layer.get("frame_margin", 0.085)),
                    scrim_alpha=float(layer.get("scrim_alpha", 0.28)),
                    scrim_direction=str(layer.get("scrim_direction", "bottom")),
                    scrim_color=str(layer.get("scrim_color") or pal_dark),
                    rim_color=layer.get("rim_color") or pal_rim,
                    rim_pt=float(layer.get("rim_pt", 1.2)),
                    shadow_tint=layer_tint,
                    name=str(layer.get("name") or "!!pframe-main"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor, cache=cache,
                )
                injected += len(created)
            elif kind == "parallax_pair":
                bg_p = _resolve_asset(deck_dir, layer["bg_image"])
                fg_p = _resolve_asset(deck_dir, layer["subject_image"]) if layer.get("subject_image") else None
                fg_box_raw = layer.get("fg_box")
                created = add_parallax_pair(
                    slide, canvas, bg_p,
                    subject_image=fg_p,
                    bg_scale=float(layer.get("bg_scale", 1.14)),
                    bg_offset=tuple(float(v) for v in layer.get("bg_offset", (0.0, 0.0))),
                    fg_box=tuple(float(v) for v in fg_box_raw) if fg_box_raw is not None else None,
                    fg_offset=tuple(float(v) for v in layer.get("fg_offset", (0.0, 0.0))),
                    fg_scale=float(layer.get("fg_scale", 1.0)),
                    scrim_alpha=float(layer.get("scrim_alpha", 0.0)),
                    scrim_color=str(layer.get("scrim_color") or pal_dark),
                    scrim_direction=str(layer.get("scrim_direction", "left")),
                    prefix=str(layer.get("prefix") or "!!parallax-"),
                    z=layer.get("z", "behind"), behind_cursor=behind_cursor, cache=cache,
                )
                injected += len(created)
            elif kind == "visual_essay_finale":
                created = add_visual_essay_finale(
                    slide, canvas,
                    line1=str(layer.get("line1", "")),
                    line2=str(layer.get("line2", "")),
                    kicker=str(layer.get("kicker", "")),
                    sub=str(layer.get("sub", "")),
                    tl=str(layer.get("tl", "")),
                    tr=str(layer.get("tr", "")),
                    bl=str(layer.get("bl", "")),
                    br=str(layer.get("br", "")),
                    pocket=str(layer.get("pocket", "mid_left")),
                    scrim_color=str(layer.get("scrim_color") or pal_dark),
                    scrim_alpha=float(layer.get("scrim_alpha", 0.38)),
                    text_color=str(layer.get("text_color", "FFFFFF")),
                    muted_color=str(layer.get("muted_color", "D6DCE6")),
                    font_name=str(layer.get("font", "Noto Sans SC")),
                    stagger=bool(layer.get("stagger", True)),
                    base_delay_ms=int(layer.get("base_delay_ms", 800)),
                    prefix=str(layer.get("prefix") or "!!essay-"),
                    behind_cursor=behind_cursor,
                )
                injected += len(created)
            elif kind in ("smart_finale", "defense_finale", "decision_finale"):
                # 统一智能尾页路由器：AI 可显式指定 mode，或传 mode="auto" 由全稿标题/议题自动自主选择
                deck_title = str(meta.get("title") or "")
                deck_ctx = " ".join(
                    [deck_title]
                    + [str(s.get("title") or "") for s in (meta.get("slides") or [])[:6]]
                )
                forced_mode = (
                    "defense" if kind == "defense_finale"
                    else ("decision" if kind == "decision_finale" else str(layer.get("mode", "auto")))
                )
                resolved_mode, _ = infer_finale_mode(
                    deck_ctx, {**layer, "mode": forced_mode}, primary_title=deck_title
                )
                unused = [field for field, mode in (("actions", "decision"), ("anchors", "defense"))
                          if layer.get(field) and resolved_mode != mode]
                if unused:
                    print(f"yf-PPT 提示：第 {page_no} 页采用 {resolved_mode} 尾页，未展示 {', '.join(unused)}。"
                          "如需同时展示行动和指标，请分成两页。", file=sys.stderr)
                if resolved_mode == "decision":
                    target_pol = str(layer.get("polarity") or deck_pal["polarity"]).strip().lower()
                    fin_pal = (
                        deck_pal
                        if target_pol == deck_pal["polarity"]
                        else build_aesthetic_palette(deck_pal["accent"], polarity=target_pol)
                    )
                    headline_txt = (
                        _as_display_text(layer.get("headline"))
                        or _as_display_text(layer.get("line2"))
                        or _as_display_text(layer.get("line1"))
                        or "下一步推进建议"
                    )
                    summary_txt = _as_display_text(layer.get("summary")) or _as_display_text(layer.get("sub"))
                    footer_txt = _as_display_text(layer.get("footer")) or _as_display_text(layer.get("bl"))
                    created = add_decision_action_finale(
                        slide, canvas,
                        headline=headline_txt,
                        summary=summary_txt,
                        actions=layer.get("actions"),
                        kicker=_as_display_text(layer.get("kicker")) or "NEXT STEPS · DECISION",
                        footer=footer_txt,
                        polarity=target_pol,
                        bg_hex=str(layer.get("bg") or fin_pal["surfaces"]["surface_1"]),
                        surface_hex=str(layer.get("surface") or fin_pal["surfaces"]["surface_2"]),
                        ink_hex=str(layer.get("ink") or fin_pal["semantic"]["text_primary"]),
                        muted_hex=str(layer.get("muted") or fin_pal["semantic"]["text_secondary"]),
                        accent_fill=str(layer.get("accent_fill") or fin_pal["semantic"]["accent_fill"]),
                        accent_text=str(layer.get("accent_text") or fin_pal["semantic"]["accent_text"]),
                        shadow_tint=str(layer.get("shadow_tint") or fin_pal["shadow_tint"]),
                        font_name=str(layer.get("font", "Noto Sans SC")),
                        stagger=bool(layer.get("stagger", False)),
                        prefix=str(layer.get("prefix") or "!!decision-"),
                        behind_cursor=behind_cursor,
                    )
                elif resolved_mode == "defense":
                    created = add_defense_anchor_finale(
                        slide, canvas,
                        line1=_as_display_text(layer.get("line1")),
                        line2=_as_display_text(layer.get("line2")) or _as_display_text(layer.get("headline")),
                        anchors=layer.get("anchors"),
                        kicker=_as_display_text(layer.get("kicker")),
                        identity=_as_display_text(layer.get("identity")) or _as_display_text(layer.get("bl")),
                        page_tag=_as_display_text(layer.get("page_tag")) or _as_display_text(layer.get("tr")),
                        scrim_color=str(layer.get("scrim_color") or pal_dark),
                        scrim_alpha=float(layer.get("scrim_alpha", 0.56)),
                        accent_hex=str(layer.get("accent") or deck_pal["accent_scale"]["400"]),
                        text_color=str(layer.get("text_color", "F4EFE6")),
                        muted_color=str(layer.get("muted_color", "D2CBBF")),
                        font_name=str(layer.get("font", "Noto Sans SC")),
                        stagger=bool(layer.get("stagger", True)),
                        base_delay_ms=int(layer.get("base_delay_ms", 380)),
                        prefix=str(layer.get("prefix") or "!!defense-"),
                        behind_cursor=behind_cursor,
                    )
                else:
                    created = add_visual_essay_finale(
                        slide, canvas,
                        line1=_as_display_text(layer.get("line1")),
                        line2=_as_display_text(layer.get("line2")) or _as_display_text(layer.get("headline")),
                        kicker=_as_display_text(layer.get("kicker")),
                        sub=_as_display_text(layer.get("sub")) or _as_display_text(layer.get("summary")),
                        tl=_as_display_text(layer.get("tl")),
                        tr=_as_display_text(layer.get("tr")) or _as_display_text(layer.get("page_tag")),
                        bl=_as_display_text(layer.get("bl")) or _as_display_text(layer.get("identity")),
                        br=_as_display_text(layer.get("br")),
                        pocket=str(layer.get("pocket", "mid_left")),
                        scrim_color=str(layer.get("scrim_color") or pal_dark),
                        scrim_alpha=float(layer.get("scrim_alpha", 0.38)),
                        text_color=str(layer.get("text_color", "FFFFFF")),
                        muted_color=str(layer.get("muted_color", "D6DCE6")),
                        font_name=str(layer.get("font", "Noto Sans SC")),
                        stagger=bool(layer.get("stagger", True)),
                        base_delay_ms=int(layer.get("base_delay_ms", 800)),
                        prefix=str(layer.get("prefix") or "!!essay-"),
                        behind_cursor=behind_cursor,
                    )
                injected += len(created)
            else:
                raise ValueError(f"未知的 motion_layers 类型：{kind}")
    return injected
