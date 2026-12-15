"""高清 120fps 友好的原生 OOXML 动效几何与材质原语。"""
from __future__ import annotations

from io import BytesIO
import math
from pathlib import Path
import re
from typing import Any

from PIL import Image, ImageDraw, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

EMU_PER_PX = 6350
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

SHADOW_PRESETS = {
    "deep-slot": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="177800" dist="0" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="46000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "lens-soft": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="127000" dist="50800" dir="10800000" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="32000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "text-subtle": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="76200" dist="19050" dir="5400000" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="30000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "fan-fold": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="114300" dist="25400" dir="2700000" algn="ctr" rotWithShape="1">'
        '<a:srgbClr val="{tint}"><a:alpha val="24000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
}


def px(val: float) -> Emu:
    return Emu(round(float(val) * EMU_PER_PX))


def _first_content_z_index(slide: Any) -> int:
    """跳过 HTML->PPTX 生成的全画布纯色背景矩形（无文字且覆盖 >=96% 画布），避免 behind 图层被底板遮死。"""
    sp_tree = slide.shapes._spTree
    prs_part = getattr(slide.part, "package", None)
    # 通过 slide.shapes 精确读取全画布无字底板数量（位于 spTree 头部索引 2 之后）
    idx = 2
    slide_w = getattr(slide.shapes._parent, "slide_width", 12192000) if hasattr(slide.shapes, "_parent") else 12192000
    # 兼容所有 python-pptx Slide 结构：从 presentation 取准确宽高
    try:
        prs = slide.part.package.presentation_part.presentation
        slide_w, slide_h = prs.slide_width, prs.slide_height
    except Exception:
        slide_w, slide_h = 12192000, 6858000
    for sh in slide.shapes:
        el = sh._element
        if el.getparent() is not sp_tree:
            continue
        pos = list(sp_tree).index(el)
        if pos > idx + 1:
            break
        has_txt = bool(sh.has_text_frame and sh.text.strip())
        is_full_bg = (
            el.tag.endswith(("}sp", "}pic"))
            and not has_txt
            and not sh.name.startswith("!!")
            and sh.left <= slide_w * 0.02
            and sh.top <= slide_h * 0.02
            and sh.width >= slide_w * 0.96
            and sh.height >= slide_h * 0.96
        )
        if is_full_bg:
            idx = pos + 1
        else:
            break
    return idx


def place_z(slide: Any, shape: Any, z: str | int = "front", *, behind_cursor: list[int] | None = None) -> None:
    """将新建对象放置到精确 Z 图层：'behind' 自动跳过全画布背景底板并置于文字之下，'front' 保持顶层。"""
    if z == "front" or z is None:
        return
    sp_tree = slide.shapes._spTree
    el = shape._element
    if el.getparent() is not sp_tree:
        return
    sp_tree.remove(el)
    if z == "behind":
        if behind_cursor is not None:
            if behind_cursor[0] < 0:
                behind_cursor[0] = _first_content_z_index(slide)
            idx = behind_cursor[0]
        else:
            idx = _first_content_z_index(slide)
        idx = max(2, min(idx, len(sp_tree)))
        sp_tree.insert(idx, el)
        if behind_cursor is not None:
            behind_cursor[0] = idx + 1
    else:
        idx = max(2, min(int(z), len(sp_tree)))
        sp_tree.insert(idx, el)
        if behind_cursor is not None and behind_cursor[0] >= 0 and idx <= behind_cursor[0]:
            behind_cursor[0] += 1


def set_outer_shadow(shape: Any, preset: str | None, *, tint_hex: str = "071324") -> None:
    """应用环境染色外阴影（默认冷墨蓝 071324 替代死黑脏影，可按场景传入暖炭/冷灰染色）。"""
    sp_pr = shape._element.find(qn("p:spPr"))
    if sp_pr is None:
        return
    old = sp_pr.find(qn("a:effectLst"))
    if old is not None:
        sp_pr.remove(old)
    tpl = SHADOW_PRESETS.get(str(preset or "").strip().lower())
    if tpl:
        tint = (tint_hex or "071324").lstrip("#").upper()
        sp_pr.append(parse_xml(tpl.format(tint=tint)))
    else:
        sp_pr.append(OxmlElement("a:effectLst"))


def set_use_bg_fill(shape: Any) -> None:
    """启用幻灯片背景填充（useBgFill=1）：穿透暗遮罩采样底层原图，严禁写入 a:noFill。"""
    el = shape._element
    el.set("useBgFill", "1")
    sp_pr = el.find(qn("p:spPr"))
    if sp_pr is None:
        return
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        node = sp_pr.find(qn(tag))
        if node is not None:
            sp_pr.remove(node)


def set_alpha_mod(shape: Any, alpha_ratio: float) -> None:
    blip = shape._element.find(".//" + qn("a:blip"))
    if blip is None:
        return
    for old in list(blip.findall(qn("a:alphaModFix"))):
        blip.remove(old)
    amt = max(0, min(100000, round(float(alpha_ratio) * 100000)))
    node = OxmlElement("a:alphaModFix")
    node.set("amt", str(amt))
    blip.append(node)


def _quad_ring_custgeom_xml(r_in_ratio: float = 0.52, slit_ratio: float = 0.055, steps: int = 12) -> str:
    """生成单个 4 封闭子路径平行十字圆环 <a:custGeom>（100000×100000 坐标系，全端零失真）。"""
    R = 50000.0
    r = max(8000.0, min(46000.0, R * float(r_in_ratio)))
    g = max(800.0, min(r * 0.45, R * float(slit_ratio)))
    a_out = math.asin(g / R)
    a_in = math.asin(g / r)
    cx = cy = 50000.0
    paths: list[str] = []
    for quad in range(4):
        base = quad * (math.pi / 2.0)
        end = (quad + 1) * (math.pi / 2.0)
        t0_out, t1_out = base + a_out, end - a_out
        t0_in, t1_in = base + a_in, end - a_in
        if t1_in <= t0_in or t1_out <= t0_out:
            continue
        pts: list[tuple[int, int]] = []
        for i in range(steps + 1):
            ang = t0_out + (t1_out - t0_out) * (i / steps)
            pts.append((round(cx + R * math.cos(ang)), round(cy + R * math.sin(ang))))
        for i in range(steps + 1):
            ang = t1_in - (t1_in - t0_in) * (i / steps)
            pts.append((round(cx + r * math.cos(ang)), round(cy + r * math.sin(ang))))
        cmds = [f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>']
        cmds.extend(f'<a:lnTo><a:pt x="{x}" y="{y}"/></a:lnTo>' for x, y in pts[1:])
        cmds.append("<a:close/>")
        paths.append(f'<a:path w="100000" h="100000">{"".join(cmds)}</a:path>')
    return (
        f'<a:custGeom xmlns:a="{NS_A}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="100000" b="100000"/>'
        f'<a:pathLst>{"".join(paths)}</a:pathLst></a:custGeom>'
    )


def add_quad_split_ring(
    slide: Any,
    cx: float,
    cy: float,
    diameter: float,
    *,
    r_in_ratio: float = 0.52,
    slit_ratio: float = 0.055,
    rot_deg: float = 0.0,
    name: str = "!!ring_1",
    use_bg_fill: bool = True,
    fill_hex: str | None = None,
    fill_alpha: float = 1.0,
    stroke_hex: str | None = None,
    stroke_pt: float = 0.0,
    shadow: str | None = "deep-slot",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> Any:
    """添加平行十字四瓣圆环（原生 <a:custGeom> + 可选 useBgFill + 深槽外阴影 + 精确旋转角）。"""
    d = max(12.0, float(diameter))
    left, top = cx - d / 2.0, cy - d / 2.0
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(left), px(top), px(d), px(d))
    shape.name = name
    sp_pr = shape._element.spPr
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is not None:
        idx = list(sp_pr).index(prst)
        sp_pr.remove(prst)
        sp_pr.insert(idx, parse_xml(_quad_ring_custgeom_xml(r_in_ratio, slit_ratio)))
    shape.rotation = float(rot_deg) % 360.0

    if use_bg_fill:
        set_use_bg_fill(shape)
    elif fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill_hex.lstrip("#"))
        if fill_alpha < 0.995:
            sf = shape.fill._xPr.find(qn("a:solidFill"))
            if sf is not None:
                clr = sf.find(qn("a:srgbClr"))
                if clr is not None:
                    a = OxmlElement("a:alpha")
                    a.set("val", str(max(0, min(100000, round(fill_alpha * 100000)))))
                    clr.append(a)
    else:
        shape.fill.background()

    if stroke_hex and stroke_pt > 0.05:
        shape.line.color.rgb = RGBColor.from_string(stroke_hex.lstrip("#"))
        shape.line.width = Pt(float(stroke_pt))
    else:
        shape.line.fill.background()

    set_outer_shadow(shape, shadow)
    place_z(slide, shape, z, behind_cursor=behind_cursor)
    return shape


def _set_run_font(run: Any, font_name: str) -> None:
    """同步写入 <a:latin> 与 <a:ea>，防止 PowerPoint/WPS 中文回退到默认宋体或等线。"""
    run.font.name = font_name
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        latin = rpr.find(qn("a:latin"))
        if latin is not None:
            rpr.insert(list(rpr).index(latin) + 1, ea)
        else:
            rpr.append(ea)
    ea.set("typeface", font_name)


def _derive_shadow_tint(bg_hex: str, shadow_tint: str | None = None) -> str:
    """基于页面底色推导低明度随境阴影染色，杜绝硬编码冷蓝与浅底白影。"""
    if shadow_tint and len(str(shadow_tint).lstrip("#")) == 6:
        return str(shadow_tint).lstrip("#").upper()
    from .palette import hex_to_oklch, oklch_to_hex

    _, bgC, bgh = hex_to_oklch(bg_hex)
    return oklch_to_hex(0.14, min(0.028, max(0.008, bgC)), bgh).lstrip("#").upper()


def add_open_orbit_ring(
    slide: Any,
    cx: float,
    cy: float,
    diameter: float,
    *,
    start_deg: float = -40.0,
    sweep_deg: float = 250.0,
    thickness: float = 0.03,
    rot_deg: float = 0.0,
    color_hex: str = "B84A27",
    alpha: float = 0.92,
    stroke_pt: float = 0.0,
    name: str = "!!orbit-cring",
    z: str | int = "front",
    behind_cursor: list[int] | None = None,
) -> Any:
    """零位图开销的矢量缺口导游环（BLOCK_ARC 细线，120fps 零解码负载）。"""
    d = max(24.0, float(diameter))
    arc = slide.shapes.add_shape(MSO_SHAPE.BLOCK_ARC, px(cx - d / 2.0), px(cy - d / 2.0), px(d), px(d))
    arc.name = name
    # OOXML blockArc 角度调整值单位：1.0 约等于 60° 比例基准（python-pptx 内部 * 100000/60000）
    arc.adjustments[0] = (float(start_deg) % 360.0) * 0.6
    arc.adjustments[1] = ((float(start_deg) + float(sweep_deg)) % 360.0) * 0.6
    arc.adjustments[2] = max(0.008, min(0.25, float(thickness)))
    arc.rotation = float(rot_deg) % 360.0
    arc.fill.solid()
    arc.fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    sf = arc.fill._xPr.find(qn("a:solidFill"))
    if sf is not None and alpha < 0.995:
        clr = sf.find(qn("a:srgbClr"))
        if clr is not None:
            a = OxmlElement("a:alpha")
            a.set("val", str(max(0, min(100000, round(alpha * 100000)))))
            clr.append(a)
    if float(stroke_pt) > 0:
        arc.line.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
        arc.line.width = Pt(float(stroke_pt))
    else:
        arc.line.fill.background()
    set_outer_shadow(arc, None)
    place_z(slide, arc, z, behind_cursor=behind_cursor)
    return arc


def add_gradient_scrim(
    slide: Any,
    bounds: tuple[float, float, float, float],
    *,
    color_hex: str = "070D14",
    peak_alpha: float = 0.62,
    mid_alpha: float | None = None,
    direction: str = "left",
    name: str = "!!closing-scrim",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> Any:
    """原生 3-stop 无缝羽化透明渐变暗晕（<a:gradFill>），零刀切边界线，替代实心黑墙。"""
    x, y, w, h = bounds
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    shape.name = name
    shape.line.fill.background()
    hex_c = color_hex.lstrip("#").upper()
    a0 = max(0, min(100000, round(float(peak_alpha) * 100000)))
    a1 = max(0, min(100000, round((float(mid_alpha) if mid_alpha is not None else float(peak_alpha) * 0.45) * 100000)))
    ang_map = {"left": 0, "right": 10800000, "top": 5400000, "bottom": 16200000}
    ang = ang_map.get(direction.strip().lower(), 0)
    grad_xml = (
        f'<a:gradFill xmlns:a="{NS_A}" rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{hex_c}"><a:alpha val="{a0}"/></a:srgbClr></a:gs>'
        f'<a:gs pos="52000"><a:srgbClr val="{hex_c}"><a:alpha val="{a1}"/></a:srgbClr></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{hex_c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'</a:gsLst><a:lin ang="{ang}" scaled="1"/></a:gradFill>'
    )
    sp_pr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        old = sp_pr.find(qn(tag))
        if old is not None:
            sp_pr.remove(old)
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is not None:
        prst.addnext(parse_xml(grad_xml))
    else:
        sp_pr.append(parse_xml(grad_xml))
    set_outer_shadow(shape, None)
    place_z(slide, shape, z, behind_cursor=behind_cursor)
    return shape


def add_bg_dim(
    slide: Any,
    canvas: tuple[float, float],
    *,
    color_hex: str = "151311",
    alpha: float = 0.34,
    name: str = "!!bg-dim",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> Any:
    """全屏低透明暗幕（配合上层 useBgFill=1 光圈实现暗幕穿刺高亮）。"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(0), px(0), px(canvas[0]), px(canvas[1]))
    shape.name = name
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    sf = shape.fill._xPr.find(qn("a:solidFill"))
    if sf is not None:
        clr = sf.find(qn("a:srgbClr"))
        if clr is not None:
            a = OxmlElement("a:alpha")
            a.set("val", str(max(0, min(100000, round(float(alpha) * 100000)))))
            clr.append(a)
    shape.line.fill.background()
    set_outer_shadow(shape, None)
    place_z(slide, shape, z, behind_cursor=behind_cursor)
    return shape


def build_edge_rotor_png(
    image_paths: list[Path],
    size: int = 880,
    *,
    inner_ratio: float = 0.34,
    gap_deg: float = 4.5,
    accent_hex: str = "B84A27",
    hub_hex: str = "151311",
    quantize: bool = True,
) -> bytes:
    """一次性将 2–4 张高清主题图合成为 1 张抗锯齿多扇区复合透明轮盘 PNG（默认 PNG8 轻量单流，120fps 零卡顿）。"""
    hi = size * 2  # 2× 超采样抗锯齿
    n = max(2, min(6, len(image_paths)))
    canvas = Image.new("RGBA", (hi, hi), (0, 0, 0, 0))
    cx = cy = hi // 2
    r_out = int(hi * 0.48)
    r_in = int(r_out * inner_ratio)
    sector_deg = 360.0 / n

    for idx, img_path in enumerate(image_paths[:n]):
        with Image.open(img_path) as raw:
            photo = ImageOps.exif_transpose(raw).convert("RGBA")
            # 稍微偏心裁切保留主体高光纹理
            fitted = ImageOps.fit(photo, (hi, hi), Image.Resampling.LANCZOS, centering=(0.55, 0.48))
        mask = Image.new("L", (hi, hi), 0)
        draw = ImageDraw.Draw(mask)
        a0 = idx * sector_deg + gap_deg / 2.0 - 90.0
        a1 = (idx + 1) * sector_deg - gap_deg / 2.0 - 90.0
        draw.pieslice((cx - r_out, cy - r_out, cx + r_out, cy + r_out), start=a0, end=a1, fill=255)
        draw.ellipse((cx - r_in, cy - r_in, cx + r_in, cy + r_in), fill=0)
        canvas.paste(fitted, (0, 0), mask)

    # 绘制极简金属外环刻度与暗核环，强化机械精密感
    overlay = Image.new("RGBA", (hi, hi), (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    ac = tuple(int(accent_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    hb = tuple(int(hub_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    od.ellipse((cx - r_in + 6, cy - r_in + 6, cx + r_in - 6, cy + r_in - 6), fill=(*hb, 232), outline=(*ac, 220), width=6)
    od.ellipse((cx - r_out, cy - r_out, cx + r_out, cy + r_out), outline=(255, 255, 255, 90), width=4)
    canvas = Image.alpha_composite(canvas, overlay)
    out_im = canvas.resize((size, size), Image.Resampling.LANCZOS)
    if quantize:
        out_im = out_im.quantize(colors=256, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.FLOYDSTEINBERG)
    buf = BytesIO()
    out_im.save(buf, format="PNG", optimize=True, compress_level=9)
    return buf.getvalue()


def build_optical_lens_png(
    image_path: Path,
    size: tuple[int, int] = (720, 720),
    *,
    shape: str = "circle",
    crop_offset: tuple[float, float] = (0.58, 0.46),
    ring_hex: str = "B84A27",
    output_scale: float = 1.5,
) -> bytes:
    """生成带超采样抗锯齿曲边与真 2K 像素密度（默认 1.5×）的光学透镜 PNG。"""
    w, h = size
    scale = max(1.0, min(2.0, float(output_scale)))
    out_w, out_h = max(120, min(1800, round(w * scale))), max(120, min(1800, round(h * scale)))
    ss = max(2.0, scale * 1.5)
    hi_w, hi_h = round(w * ss), round(h * ss)
    with Image.open(image_path) as raw:
        photo = ImageOps.exif_transpose(raw).convert("RGBA")
        fitted = ImageOps.fit(photo, (hi_w, hi_h), Image.Resampling.LANCZOS, centering=crop_offset)

    mask = Image.new("L", (hi_w, hi_h), 0)
    draw = ImageDraw.Draw(mask)
    if shape == "arc_right":
        draw.pieslice((0, 0, hi_w * 2, hi_h), start=115, end=245, fill=255)
    elif shape == "arc_left":
        draw.pieslice((-hi_w, 0, hi_w, hi_h), start=-65, end=65, fill=255)
    else:
        draw.ellipse((4, 4, hi_w - 4, hi_h - 4), fill=255)

    out = Image.new("RGBA", (hi_w, hi_h), (0, 0, 0, 0))
    out.paste(fitted, (0, 0), mask)
    if shape == "circle":
        ac = tuple(int(ring_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
        od = ImageDraw.Draw(out)
        od.ellipse((8, 8, hi_w - 8, hi_h - 8), outline=(*ac, 185), width=max(6, round(3 * ss)))
    final = out.resize((out_w, out_h), Image.Resampling.LANCZOS)
    buf = BytesIO()
    final.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def build_sunburst_png(size: int = 960, *, color_hex: str = "F59E0B", rays: int = 18) -> bytes:
    """程序化生成轻量半透明放射光盘 PNG，用于章节爆发切换与边缘微光。"""
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    cx = cy = size / 2.0
    rgb = tuple(int(color_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    r_max = size * 0.48
    step = 360.0 / max(8, rays)
    for i in range(rays):
        ang = math.radians(i * step)
        half = math.radians(step * 0.16)
        p1 = (cx + r_max * math.cos(ang - half), cy + r_max * math.sin(ang - half))
        p2 = (cx + r_max * math.cos(ang + half), cy + r_max * math.sin(ang + half))
        draw.polygon([(cx, cy), p1, p2], fill=(*rgb, 90))
    # 径向羽化衰减
    grad = Image.radial_gradient("L").resize((size, size))
    falloff = grad.point([round(255 * max(0.0, 1.0 - (v / 255.0) ** 1.35)) for v in range(256)])
    r_ch, g_ch, b_ch, a_ch = img.split()
    blended_a = Image.composite(a_ch, Image.new("L", (size, size), 0), falloff)
    img = Image.merge("RGBA", (r_ch, g_ch, b_ch, blended_a))
    buf = BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# v2.0.0 新增：安全 <p:timing> 并入 + 有机电影级纯原生 OOXML 动效原语
# （花瓣旋转镂空、原生 pie 同轴折扇、电影双幕推镜、透视胶囊浪、轮盘变焦、羽化缎带）
# ---------------------------------------------------------------------------

def _set_solid_alpha(shape: Any, color_hex: str, alpha: float) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    if alpha < 0.995:
        sf = shape.fill._xPr.find(qn("a:solidFill"))
        if sf is not None:
            clr = sf.find(qn("a:srgbClr"))
            if clr is not None:
                a = OxmlElement("a:alpha")
                a.set("val", str(max(0, min(100000, round(float(alpha) * 100000)))))
                clr.append(a)


def append_slide_timing_effects(slide: Any, builders: list[Any]) -> int:
    """将动效 <p:par> 安全并入幻灯片 <p:timing> 的自动 withEffect 组，不破坏既有文字入场时序。"""
    if not builders:
        return 0
    sld = slide._element
    timing = sld.find(qn("p:timing"))
    if timing is None:
        id_box = [4]

        def _next_id() -> int:
            id_box[0] += 1
            return id_box[0]

        children = "".join(b(_next_id) for b in builders)
        xml = (
            f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par>'
            f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            f'<p:par><p:cTn id="3" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{children}</p:childTnLst></p:cTn></p:par></p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst></p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
        )
        node = parse_xml(xml)
        ext = sld.find(qn("p:extLst"))
        if ext is not None:
            ext.addprevious(node)
        else:
            sld.append(node)
        return len(builders)

    # 已有 <p:timing>：读取最大 cTn/@id 并安全插入 mainSeq 首个自动 withEffect 容器
    max_id = 2
    for ctn in timing.iter(qn("p:cTn")):
        raw = ctn.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    id_box = [max_id]

    def _next_id() -> int:
        id_box[0] += 1
        return id_box[0]

    main_seq = None
    for ctn in timing.iter(qn("p:cTn")):
        if ctn.get("nodeType") == "mainSeq":
            main_seq = ctn
            break
    if main_seq is None:
        return 0
    seq_children = main_seq.find(qn("p:childTnLst"))
    if seq_children is None:
        seq_children = OxmlElement("p:childTnLst")
        main_seq.append(seq_children)

    target_lst = None
    for par in seq_children.findall(qn("p:par")):
        outer_ctn = par.find(qn("p:cTn"))
        if outer_ctn is None:
            continue
        st = outer_ctn.find(qn("p:stCondLst"))
        is_auto = st is not None and any(c.get("evt") == "onBegin" for c in st.findall(qn("p:cond")))
        if is_auto:
            inner_par = outer_ctn.find(f"{qn('p:childTnLst')}/{qn('p:par')}")
            if inner_par is not None:
                inner_ctn = inner_par.find(qn("p:cTn"))
                if inner_ctn is not None:
                    target_lst = inner_ctn.find(qn("p:childTnLst"))
                    if target_lst is None:
                        target_lst = OxmlElement("p:childTnLst")
                        inner_ctn.append(target_lst)
                    break

    if target_lst is None:
        id_o, id_i = _next_id(), _next_id()
        seq_id = main_seq.get("id", "2")
        auto_par = parse_xml(
            f'<p:par xmlns:p="{NS_P}"><p:cTn id="{id_o}" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="{seq_id}"/></p:cond></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="{id_i}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst/></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        )
        seq_children.insert(0, auto_par)
        target_lst = auto_par.find(f".//{qn('p:childTnLst')}/{qn('p:par')}/{qn('p:cTn')}/{qn('p:childTnLst')}")

    for b in builders:
        el = parse_xml(b(_next_id))
        target_lst.append(el)
    return len(builders)


def append_click_step_effects(slide: Any, step_groups: list[tuple[int, list[int]]]) -> int:
    """将按步序分组的 shape_id 写入标准 OOXML <p:timing> 点击步进揭露链（nodeType='clickEffect'，不冲突自动入场）。

    参数：step_groups 为 [(step_order, [shape_id, ...]), ...]；静态终态与 PDF 导出时全部对象保持完整可见。
    自动合并重复步序、过滤非正整数与 bool、跨步去重 shape_id，跳过空组并按 ECMA-376 顺序维护 <p:bldLst>。
    """
    merged: dict[int, list[int]] = {}
    seen_spids: set[int] = set()
    for raw_step, raw_sids in step_groups:
        if isinstance(raw_step, bool):
            continue
        try:
            step_no = int(raw_step)
        except (TypeError, ValueError):
            continue
        if step_no < 1 or not raw_sids:
            continue
        bucket = merged.setdefault(step_no, [])
        for raw_sid in raw_sids:
            if isinstance(raw_sid, bool):
                continue
            try:
                sid = int(raw_sid)
            except (TypeError, ValueError):
                continue
            if sid > 0 and sid not in seen_spids:
                seen_spids.add(sid)
                bucket.append(sid)

    ordered = [(step_no, sids) for step_no, sids in sorted(merged.items()) if sids]
    if not ordered:
        return 0
    sld = slide._element
    timing = sld.find(qn("p:timing"))
    if timing is None:
        base_xml = (
            f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par>'
            f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/>'
            f'</p:cTn>'
            f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
            f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
        )
        timing = parse_xml(base_xml)
        ext = sld.find(qn("p:extLst"))
        if ext is not None:
            ext.addprevious(timing)
        else:
            sld.append(timing)

    max_id = 2
    for ctn in timing.iter(qn("p:cTn")):
        raw = ctn.get("id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    id_box = [max_id]

    def _nid() -> int:
        id_box[0] += 1
        return id_box[0]

    main_seq = None
    for ctn in timing.iter(qn("p:cTn")):
        if ctn.get("nodeType") == "mainSeq":
            main_seq = ctn
            break
    if main_seq is None:
        return 0
    seq_children = main_seq.find(qn("p:childTnLst"))
    if seq_children is None:
        seq_children = OxmlElement("p:childTnLst")
        main_seq.append(seq_children)

    added_spids: list[int] = []
    for _step_no, spids in ordered:
        id_outer = _nid()
        id_inner = _nid()
        inner_pars: list[str] = []
        for s_pos, spid in enumerate(spids):
            id_eff = _nid()
            id_set = _nid()
            id_fade = _nid()
            node_type = "clickEffect" if s_pos == 0 else "withEffect"
            inner_pars.append(
                f'<p:par xmlns:p="{NS_P}">'
                f'<p:cTn id="{id_eff}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node_type}">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                f'<p:childTnLst>'
                f'<p:set><p:cBhvr><p:cTn id="{id_set}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                f'<p:to><p:strVal val="visible"/></p:to></p:set>'
                f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{id_fade}" dur="320"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                f'</p:childTnLst></p:cTn></p:par>'
            )
            added_spids.append(spid)
        step_xml = (
            f'<p:par xmlns:p="{NS_P}"><p:cTn id="{id_outer}" fill="hold">'
            f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
            f'<p:childTnLst><p:par><p:cTn id="{id_inner}" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(inner_pars)}</p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        )
        seq_children.append(parse_xml(step_xml))

    # Per MS-OI29500：<p:bldP> 仅允许指向含 txBody 的 <p:sp>，并严守 <p:timing> 子序 tnLst -> bldLst -> extLst
    text_sp_ids: set[int] = set()
    sp_tree = sld.find(f".//{{{NS_P}}}cSld/{{{NS_P}}}spTree")
    if sp_tree is not None:
        for sp_el in sp_tree.findall(f".//{{{NS_P}}}sp"):
            if sp_el.find(f"{{{NS_P}}}txBody") is None:
                continue
            c_nv_pr = sp_el.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
            if c_nv_pr is not None and (c_nv_pr.get("id") or "").isdigit():
                text_sp_ids.add(int(c_nv_pr.get("id")))

    bld_targets = [sid for sid in added_spids if sid in text_sp_ids]
    if bld_targets:
        bld_lst = timing.find(qn("p:bldLst"))
        if bld_lst is None:
            bld_lst = OxmlElement("p:bldLst")
            t_ext = timing.find(qn("p:extLst"))
            if t_ext is not None:
                t_ext.addprevious(bld_lst)
            else:
                timing.append(bld_lst)
        existing_bld = {
            int(el.get("spid"))
            for el in bld_lst.findall(qn("p:bldP"))
            if (el.get("spid") or "").isdigit()
        }
        for sid in bld_targets:
            if sid not in existing_bld:
                bld_lst.append(parse_xml(f'<p:bldP xmlns:p="{NS_P}" spid="{sid}" grpId="0"/>'))
                existing_bld.add(sid)

    return len(added_spids)


def _petal_mask_custgeom_xml(hole_ratio: float = 0.145, steps: int = 14) -> str:
    """生成单形状反绕 4 瓣双弧尖花瓣镂空遮罩 <a:custGeom>（CW 外框 + CCW 有机四瓣窗孔）。"""
    cx = cy = 50000.0
    r_tip = max(4000.0, min(44000.0, 50000.0 * float(hole_ratio)))
    r_waist = r_tip * 0.27
    bulge = r_tip * 0.34

    # 外框：屏幕坐标系（Y向下）顺时针 CW，符号面积 > 0
    outer_cmds = (
        '<a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
        '<a:lnTo><a:pt x="100000" y="0"/></a:lnTo>'
        '<a:lnTo><a:pt x="100000" y="100000"/></a:lnTo>'
        '<a:lnTo><a:pt x="0" y="100000"/></a:lnTo>'
        "<a:close/>"
    )

    # 内孔：4 片双弧尖瓣按角度递减（CCW，符号面积 < 0）严格反绕；与外框写入同一 <a:path> 确保 PowerPoint/WPS/LibreOffice 全端精确镂空
    pts: list[tuple[int, int]] = []
    for k in (3, 2, 1, 0):
        ang_mid = (k * 90.0 + 45.0) * math.pi / 180.0
        ang_hi = ang_mid + math.pi / 4.0
        ang_lo = ang_mid - math.pi / 4.0
        p_hi = (cx + r_waist * math.cos(ang_hi), cy + r_waist * math.sin(ang_hi))
        p_tip = (cx + r_tip * math.cos(ang_mid), cy + r_tip * math.sin(ang_mid))
        p_lo = (cx + r_waist * math.cos(ang_lo), cy + r_waist * math.sin(ang_lo))
        # 上缘弧控制点（外鼓）
        nx1, ny1 = -math.sin(ang_mid), math.cos(ang_mid)
        c1 = ((p_hi[0] + p_tip[0]) * 0.5 + bulge * nx1, (p_hi[1] + p_tip[1]) * 0.5 + bulge * ny1)
        # 下缘弧控制点（外鼓）
        c2 = ((p_tip[0] + p_lo[0]) * 0.5 - bulge * nx1, (p_tip[1] + p_lo[1]) * 0.5 - bulge * ny1)

        def _quad(p0: tuple[float, float], pc: tuple[float, float], p1: tuple[float, float], skip_first: bool) -> None:
            for i in range(1 if skip_first else 0, steps + 1):
                t = i / steps
                u = 1.0 - t
                x = round(u * u * p0[0] + 2 * u * t * pc[0] + t * t * p1[0])
                y = round(u * u * p0[1] + 2 * u * t * pc[1] + t * t * p1[1])
                pts.append((max(100, min(99900, x)), max(100, min(99900, y))))

        _quad(p_hi, c1, p_tip, skip_first=bool(pts))
        _quad(p_tip, c2, p_lo, skip_first=True)

    inner_cmds = [f'<a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>']
    inner_cmds.extend(f'<a:lnTo><a:pt x="{x}" y="{y}"/></a:lnTo>' for x, y in pts[1:])
    inner_cmds.append("<a:close/>")
    combined_path = f'<a:path w="100000" h="100000">{outer_cmds}{"".join(inner_cmds)}</a:path>'
    return (
        f'<a:custGeom xmlns:a="{NS_A}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="100000" b="100000"/>'
        f'<a:pathLst>{combined_path}</a:pathLst></a:custGeom>'
    )


def add_petal_bloom_mask(
    slide: Any,
    canvas: tuple[float, float],
    *,
    mode: str = "morph",
    state: str = "closed",
    cx: float | None = None,
    cy: float | None = None,
    color_hex: str = "070D14",
    alpha: float | None = None,
    hole_ratio: float = 0.145,
    rot_deg: float | None = None,
    scale: float | None = None,
    spin_deg: float = 180.0,
    dur_ms: int = 1800,
    fade_delay_ms: int = 500,
    fade_dur_ms: int = 1000,
    name: str = "!!petal-mask",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> Any:
    """花瓣旋转镂空绽放遮罩（源自 d1_muzi）：1.65× 对角线外框保 360° 零露边，支持 Morph 与单页三联电影动画。"""
    diag = math.hypot(canvas[0], canvas[1])
    base_d = round(diag * 1.65)
    mode_l = str(mode or "morph").strip().lower()
    state_l = str(state or "closed").strip().lower()

    if scale is not None:
        d = base_d * float(scale)
    elif mode_l == "morph" and state_l == "open":
        d = base_d * 4.2
    else:
        d = base_d

    if rot_deg is None:
        rot_deg = 150.0 if (mode_l == "morph" and state_l == "open") else 0.0
    if alpha is None:
        alpha = 0.0 if (mode_l == "morph" and state_l == "open") else 0.90

    px_cx = float(canvas[0] * 0.5 if cx is None else cx)
    px_cy = float(canvas[1] * 0.5 if cy is None else cy)
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(px_cx - d / 2.0), px(px_cy - d / 2.0), px(d), px(d))
    shape.name = name
    sp_pr = shape._element.spPr
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is not None:
        idx = list(sp_pr).index(prst)
        sp_pr.remove(prst)
        sp_pr.insert(idx, parse_xml(_petal_mask_custgeom_xml(hole_ratio=hole_ratio)))
    shape.rotation = float(rot_deg) % 360.0
    _set_solid_alpha(shape, color_hex, alpha)
    shape.line.fill.background()
    set_outer_shadow(shape, None)
    place_z(slide, shape, z, behind_cursor=behind_cursor)

    if mode_l == "single_slide":
        spid = shape.shape_id
        by_rot = round(float(spin_deg) * 60000)
        d_ms = max(400, int(dur_ms))
        f_del = max(0, int(fade_delay_ms))
        f_dur = max(300, int(fade_dur_ms))

        def _b_spin(nid: Any) -> str:
            return (
                f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="8" presetClass="emph" '
                f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                f'<p:animRot by="{by_rot}"><p:cBhvr><p:cTn id="{nid()}" dur="{d_ms}" decel="45000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animRot>'
                f'</p:childTnLst></p:cTn></p:par>'
            )

        def _b_scale(nid: Any) -> str:
            return (
                f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="6" presetClass="emph" '
                f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                f'<p:animScale><p:cBhvr><p:cTn id="{nid()}" dur="{d_ms}" decel="50000" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
                f'<p:by x="1200000" y="1200000"/></p:animScale>'
                f'</p:childTnLst></p:cTn></p:par>'
            )

        def _b_fade(nid: Any) -> str:
            return (
                f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="10" presetClass="exit" '
                f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                f'<p:stCondLst><p:cond delay="{f_del}"/></p:stCondLst><p:childTnLst>'
                f'<p:animEffect transition="out" filter="fade"><p:cBhvr>'
                f'<p:cTn id="{nid()}" dur="{f_dur}" fill="hold"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                f'</p:childTnLst></p:cTn></p:par>'
            )

        append_slide_timing_effects(slide, [_b_spin, _b_scale, _b_fade])
    return shape


def add_folding_fan_blades(
    slide: Any,
    canvas: tuple[float, float],
    *,
    state: str = "open",
    corner: str = "bottom_right",
    blades: int = 7,
    radius: float | None = None,
    blade_deg: float = 20.0,
    step_deg: float | None = None,
    cx: float | None = None,
    cy: float | None = None,
    start_rot: float | None = None,
    folded_rot: float | None = None,
    use_bg_fill: bool = True,
    fill_hex: str | None = None,
    fill_alpha: float = 0.85,
    rim_hex: str | None = "D6CFC4",
    rim_alpha: float = 0.24,
    rim_pt: float = 0.9,
    shadow: str | None = "fan-fold",
    prefix: str = "!!fan_a_",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """原生 prst='pie' 同轴折扇/精密涡轮扇叶（源自 d4_kt）：满圆包围盒锁死圆心枢轴 + useBgFill 画面不歪 + 立体折痕影。"""
    w, h = float(canvas[0]), float(canvas[1])
    n = max(3, min(11, int(blades)))
    r = float(radius if radius is not None else min(w, h) * 0.96)
    corner_l = str(corner or "bottom_right").strip().lower()

    presets = {
        "bottom_right": (w * 0.96, h * 1.04, 252.0, -16.0, 274.0),
        "bottom_left": (w * 0.04, h * 1.04, 268.0, 16.0, 246.0),
        "top_right": (w * 0.96, -h * 0.04, 92.0, 16.0, 68.0),
        "top_left": (w * 0.04, -h * 0.04, 72.0, -16.0, 96.0),
        "bottom_center": (w * 0.50, h * 1.08, 212.0, 16.0, 260.0),
    }
    def_cx, def_cy, def_start, def_step, def_fold = presets.get(corner_l, presets["bottom_right"])
    px_cx = float(def_cx if cx is None else cx)
    px_cy = float(def_cy if cy is None else cy)
    s_rot = float(def_start if start_rot is None else start_rot)
    d_step = float(def_step if step_deg is None else step_deg)
    f_rot = float(def_fold if folded_rot is None else folded_rot)
    # 防止单扇跨度 >= 170° 触发 Morph 最短路反旋
    max_span = abs(d_step) * max(1, n - 1)
    if max_span > 162.0:
        d_step = math.copysign(162.0 / max(1, n - 1), d_step)

    state_l = str(state or "open").strip().lower()
    adj2_val = round((float(blade_deg) + 1.2) * 60000)  # +1.2° 抗锯齿防漏缝
    d = 2.0 * r
    created: list[Any] = []

    for i in range(n):
        sh = slide.shapes.add_shape(MSO_SHAPE.PIE, px(px_cx - r), px(px_cy - r), px(d), px(d))
        sh.name = f"{prefix}{i + 1}"
        # 精确写入 OOXML <a:avLst>（单位 = 度 × 60000），杜绝 python-pptx 系数差异
        prst = sh._element.spPr.find(qn("a:prstGeom"))
        if prst is not None:
            old_av = prst.find(qn("a:avLst"))
            if old_av is not None:
                prst.remove(old_av)
            prst.append(parse_xml(
                f'<a:avLst xmlns:a="{NS_A}">'
                f'<a:gd name="adj1" fmla="val 0"/>'
                f'<a:gd name="adj2" fmla="val {adj2_val}"/>'
                f'</a:avLst>'
            ))
        rot = f_rot if state_l == "folded" else (s_rot + i * d_step)
        sh.rotation = rot % 360.0
        if use_bg_fill:
            set_use_bg_fill(sh)
        elif fill_hex:
            _set_solid_alpha(sh, fill_hex, fill_alpha)
        else:
            _set_solid_alpha(sh, "24201C", fill_alpha)
        if state_l != "folded" and rim_hex and rim_pt > 0.05:
            sh.line.color.rgb = RGBColor.from_string(rim_hex.lstrip("#"))
            sh.line.width = Pt(float(rim_pt))
            if rim_alpha < 0.995:
                ln = sh._element.spPr.find(qn("a:ln"))
                if ln is not None:
                    clr = ln.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}")
                    if clr is not None:
                        a_el = OxmlElement("a:alpha")
                        a_el.set("val", str(max(0, min(100000, round(float(rim_alpha) * 100000)))))
                        clr.append(a_el)
        else:
            sh.line.fill.background()
        # 收拢藏画外时关闭外阴影防漏黑边
        set_outer_shadow(sh, None if state_l == "folded" else shadow)
        place_z(slide, sh, z, behind_cursor=behind_cursor)
        created.append(sh)
    return created


def add_cinema_curtain(
    slide: Any,
    canvas: tuple[float, float],
    *,
    mode: str = "single_slide",
    state: str = "closed",
    color_hex: str = "05090F",
    bar_ratio: float = 0.16,
    dur_ms: int = 1400,
    zoom_image: Path | None = None,
    zoom_scale: float = 1.14,
    zoom_dur_ms: int = 7500,
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """电影级上下双幕拉开 + 可选底层 120fps 慢推镜（源自 d2_wps）：支持单页四维正交动画与 Morph 宽银幕拉开。"""
    w, h = float(canvas[0]), float(canvas[1])
    mode_l = str(mode or "single_slide").strip().lower()
    state_l = str(state or "closed").strip().lower()
    created: list[Any] = []
    timing_builders: list[Any] = []

    if zoom_image is not None and zoom_image.is_file():
        pic = slide.shapes.add_picture(str(zoom_image), px(0), px(0), px(w), px(h))
        pic.name = "!!cinema-zoom-bg"
        place_z(slide, pic, "behind", behind_cursor=behind_cursor)
        created.append(pic)
        if mode_l == "single_slide":
            spid_bg = pic.shape_id
            by_val = round(float(zoom_scale) * 100000)
            z_dur = max(1500, int(zoom_dur_ms))

            def _b_zoom(nid: Any, sid: int = spid_bg, bv: int = by_val, zd: int = z_dur) -> str:
                return (
                    f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="6" presetClass="emph" '
                    f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                    f'<p:animScale><p:cBhvr><p:cTn id="{nid()}" dur="{zd}" decel="30000" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl></p:cBhvr>'
                    f'<p:by x="{bv}" y="{bv}"/></p:animScale></p:childTnLst></p:cTn></p:par>'
                )

            timing_builders.append(_b_zoom)

    if mode_l == "morph":
        bh = h * max(0.05, min(0.50, float(bar_ratio)))
        y_top = -bh - 20.0 if state_l == "open" else 0.0
        y_bot = h + 20.0 if state_l == "open" else h - bh
    else:
        bh = h * 0.5
        y_top, y_bot = 0.0, h * 0.5

    top_sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(0), px(y_top), px(w), px(bh))
    top_sh.name = "!!curtain-top"
    _set_solid_alpha(top_sh, color_hex, 1.0)
    top_sh.line.fill.background()
    set_outer_shadow(top_sh, None)
    place_z(slide, top_sh, z, behind_cursor=behind_cursor)
    created.append(top_sh)

    bot_sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(0), px(y_bot), px(w), px(bh))
    bot_sh.name = "!!curtain-bot"
    _set_solid_alpha(bot_sh, color_hex, 1.0)
    bot_sh.line.fill.background()
    set_outer_shadow(bot_sh, None)
    place_z(slide, bot_sh, z, behind_cursor=behind_cursor)
    created.append(bot_sh)

    if mode_l == "single_slide":
        d_ms = max(400, int(dur_ms))
        for sid, expr in ((top_sh.shape_id, "#ppt_y-#ppt_h"), (bot_sh.shape_id, "#ppt_y+#ppt_h")):
            def _b_fly(nid: Any, spid: int = sid, target_expr: str = expr, dm: int = d_ms) -> str:
                return (
                    f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="2" presetClass="exit" '
                    f'presetSubtype="1" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                    f'<p:anim calcmode="lin" valueType="num"><p:cBhvr>'
                    f'<p:cTn id="{nid()}" dur="{dm}" decel="70000" fill="hold"/>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
                    f'<p:tav tm="100000"><p:val><p:strVal val="{target_expr}"/></p:val></p:tav>'
                    f'</p:tavLst></p:anim>'
                    f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold">'
                    f'<p:stCondLst><p:cond delay="{dm}"/></p:stCondLst></p:cTn>'
                    f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                    f'<p:to><p:strVal val="hidden"/></p:to></p:set>'
                    f'</p:childTnLst></p:cTn></p:par>'
                )

            timing_builders.append(_b_fly)

    if timing_builders:
        append_slide_timing_effects(slide, timing_builders)
    return created


def add_capsule_wave(
    slide: Any,
    rects: list[list[float]],
    *,
    use_bg_fill: bool = True,
    fill_hex: str | None = None,
    fill_alpha: float = 0.28,
    stroke_hex: str | None = None,
    stroke_pt: float = 0.0,
    shadow: str | None = "lens-soft",
    prefix: str = "!!capsule-",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """透视胶囊浪（源自 d3_xiaoxu）：全圆端帽胶囊配 useBgFill 穿透暗罩，跨页波浪起伏或聚散形变。"""
    created: list[Any] = []
    for idx, item in enumerate(rects, 1):
        x, y, w, h = float(item[0]), float(item[1]), float(item[2]), float(item[3])
        rot = float(item[4]) if len(item) >= 5 else 0.0
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(x), px(y), px(w), px(h))
        sh.name = f"{prefix}{idx}"
        try:
            sh.adjustments[0] = 0.5
        except Exception:
            pass
        sh.rotation = rot % 360.0
        if use_bg_fill:
            set_use_bg_fill(sh)
        elif fill_hex:
            _set_solid_alpha(sh, fill_hex, fill_alpha)
        else:
            _set_solid_alpha(sh, "24201C", fill_alpha)
        if stroke_hex and stroke_pt > 0.05:
            sh.line.color.rgb = RGBColor.from_string(stroke_hex.lstrip("#"))
            sh.line.width = Pt(float(stroke_pt))
        else:
            sh.line.fill.background()
        set_outer_shadow(sh, shadow)
        place_z(slide, sh, z, behind_cursor=behind_cursor)
        created.append(sh)
    return created


def add_wheel_anchor(
    slide: Any,
    canvas: tuple[float, float],
    *,
    state: str = "left",
    cx: float | None = None,
    cy: float | None = None,
    diameter: float | None = None,
    rot_deg: float = 0.0,
    use_bg_fill: bool = True,
    hub_color: str = "151311",
    hub_ratio: float = 0.42,
    accent_hex: str = "B84A27",
    prefix: str = "!!wheel-",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """轮盘变焦锚点（源自 d3_xiaoxu）：居中章盘 ↔ 左/右缘半圆侧栏连续旋转缩放，绝不被硬盒斩断。"""
    w, h = float(canvas[0]), float(canvas[1])
    st = str(state or "left").strip().lower()
    if st == "center":
        d = float(diameter or h * 0.72)
        px_cx, px_cy = float(w * 0.5 if cx is None else cx), float(h * 0.5 if cy is None else cy)
    elif st == "right":
        d = float(diameter or h * 0.88)
        px_cx, px_cy = float(w * 1.06 if cx is None else cx), float(h * 0.5 if cy is None else cy)
    else:
        d = float(diameter or h * 0.88)
        px_cx, px_cy = float(-w * 0.06 if cx is None else cx), float(h * 0.5 if cy is None else cy)

    outer = slide.shapes.add_shape(MSO_SHAPE.OVAL, px(px_cx - d / 2.0), px(px_cy - d / 2.0), px(d), px(d))
    outer.name = f"{prefix}outer"
    outer.rotation = float(rot_deg) % 360.0
    if use_bg_fill:
        set_use_bg_fill(outer)
    else:
        _set_solid_alpha(outer, "24201C", 0.78)
    outer.line.color.rgb = RGBColor.from_string(accent_hex.lstrip("#"))
    outer.line.width = Pt(1.8)
    set_outer_shadow(outer, "lens-soft")
    place_z(slide, outer, z, behind_cursor=behind_cursor)

    hd = d * max(0.22, min(0.72, float(hub_ratio)))
    hub = slide.shapes.add_shape(MSO_SHAPE.OVAL, px(px_cx - hd / 2.0), px(px_cy - hd / 2.0), px(hd), px(hd))
    hub.name = f"{prefix}hub"
    hub.rotation = (-float(rot_deg)) % 360.0
    _set_solid_alpha(hub, hub_color, 0.90)
    hub.line.color.rgb = RGBColor.from_string(accent_hex.lstrip("#"))
    hub.line.width = Pt(1.2)
    set_outer_shadow(hub, "deep-slot")
    place_z(slide, hub, z, behind_cursor=behind_cursor)
    return [outer, hub]


def add_ribbon_bar(
    slide: Any,
    bounds: tuple[float, float, float, float],
    *,
    color_hex: str = "FFFFFF",
    peak_alpha: float = 0.20,
    name: str = "!!ribbon-bar",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> Any:
    """两端 alpha=0 羽化渐变缎带（源自 d2_wps），为电影标题/副标提供无硬边高亮托底。"""
    x, y, w, h = bounds
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    sh.name = name
    sh.line.fill.background()
    hex_c = color_hex.lstrip("#").upper()
    a_mid = max(0, min(100000, round(float(peak_alpha) * 100000)))
    grad_xml = (
        f'<a:gradFill xmlns:a="{NS_A}" rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{hex_c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'<a:gs pos="50000"><a:srgbClr val="{hex_c}"><a:alpha val="{a_mid}"/></a:srgbClr></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{hex_c}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>'
    )
    sp_pr = sh._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        old = sp_pr.find(qn(tag))
        if old is not None:
            sp_pr.remove(old)
    prst = sp_pr.find(qn("a:prstGeom"))
    if prst is not None:
        prst.addnext(parse_xml(grad_xml))
    else:
        sp_pr.append(parse_xml(grad_xml))
    set_outer_shadow(sh, None)
    place_z(slide, sh, z, behind_cursor=behind_cursor)
    return sh


# ---------------------------------------------------------------------------
# v2.5.0 剧场叙事 × Hub-and-Spoke 原生 120fps 动效原语（零折扇套娃依赖）
# ---------------------------------------------------------------------------

NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def set_bookend_blinds_transition(
    slide: Any,
    *,
    direction: str = "vert",
    dur_ms: int = 1100,
) -> str:
    """注入标准 ECMA-376 原生 3D 百叶切换（<p:blinds dir='vert|horz'/>），推荐仅用于首幕与终章闭环。"""
    dir_norm = "horz" if str(direction or "vert").strip().lower().startswith("h") else "vert"
    dur = max(350, min(2200, int(dur_ms)))
    spd = "slow" if dur > 1050 else ("fast" if dur <= 500 else "med")
    sld = slide._element
    tag_trans = f"{{{NS_P}}}transition"
    tag_mc_ac = f"{{{NS_MC}}}AlternateContent"
    tag_clr_map = f"{{{NS_P}}}clrMapOvr"
    tag_c_sld = f"{{{NS_P}}}cSld"
    tag_timing = f"{{{NS_P}}}timing"
    tag_ext = f"{{{NS_P}}}extLst"

    for ch in list(sld):
        if ch.tag == tag_trans:
            sld.remove(ch)
        elif ch.tag == tag_mc_ac and ch.find(f".//{tag_trans}") is not None:
            sld.remove(ch)

    # 补齐 ECMA-376 mc:Ignorable="p14"，确保 p14:dur 扩展属性在各版 Office 规范兼容
    from lxml import etree as _etree

    ignorable_attr = f"{{{NS_MC}}}Ignorable"
    ign_tokens = [tok for tok in (sld.get(ignorable_attr) or "").split() if tok]
    if "p14" not in ign_tokens:
        ign_tokens.append("p14")
    if "mc" not in sld.nsmap or "p14" not in sld.nsmap:
        _etree.register_namespace("mc", NS_MC)
        _etree.register_namespace("p14", NS_P14)
    sld.set(ignorable_attr, " ".join(ign_tokens))

    node = parse_xml(
        f'<p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" spd="{spd}" p14:dur="{dur}">'
        f'<p:blinds dir="{dir_norm}"/></p:transition>'
    )
    anchor = sld.find(tag_clr_map)
    if anchor is None:
        anchor = sld.find(tag_c_sld)
    if anchor is not None:
        sld.insert(list(sld).index(anchor) + 1, node)
    else:
        nxt = sld.find(tag_timing)
        if nxt is None:
            nxt = sld.find(tag_ext)
        if nxt is not None:
            sld.insert(list(sld).index(nxt), node)
        else:
            sld.append(node)
    return dir_norm


def add_depth_rail(
    slide: Any,
    canvas: tuple[float, float],
    *,
    side: str = "left",
    mode: str = "depth",
    level: str = "hub",
    progress: float = 0.0,
    x: float | None = None,
    y_top: float | None = None,
    y_bottom: float | None = None,
    line_color: str = "C0C4CB",
    dot_color: str = "F4F3EF",
    line_alpha: float = 0.55,
    dot_size: float = 18.0,
    prefix: str = "!!rail-",
    z: str | int = "front",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """极简侧边虚线深度电梯轨（2 个原生矢量节点：sysDot 竖线 + 滑行圆点，取代粗重进度条）。"""
    w, h = float(canvas[0]), float(canvas[1])
    side_l = str(side or "left").strip().lower()
    rx = float(x if x is not None else (w * 0.032 if side_l != "right" else w * 0.968))
    yt = float(y_top if y_top is not None else h * 0.14)
    yb = float(y_bottom if y_bottom is not None else h * 0.86)
    if yb <= yt:
        yb = yt + h * 0.5

    mode_l = str(mode or "depth").strip().lower()
    if mode_l == "linear":
        t = max(0.0, min(1.0, float(progress)))
    else:
        lvl = str(level or "hub").strip().lower()
        t = 0.0 if lvl in ("hub", "top", "overview") else (0.5 if lvl in ("mid", "middle") else 1.0)

    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, px(rx), px(yt), px(rx), px(yb))
    conn.name = f"{prefix}track"
    conn.line.color.rgb = RGBColor.from_string(str(line_color).lstrip("#"))
    conn.line.width = Pt(1.25)
    ln_el = conn.line._get_or_add_ln()
    sf = ln_el.find(qn("a:solidFill"))
    if sf is not None and line_alpha < 0.995:
        clr = sf.find(qn("a:srgbClr"))
        if clr is not None:
            a = OxmlElement("a:alpha")
            a.set("val", str(max(0, min(100000, round(float(line_alpha) * 100000)))))
            clr.append(a)
    for old_dash in ln_el.findall(qn("a:prstDash")):
        ln_el.remove(old_dash)
    dash = OxmlElement("a:prstDash")
    dash.set("val", "sysDot")
    ln_el.append(dash)
    set_outer_shadow(conn, None)
    place_z(slide, conn, z, behind_cursor=behind_cursor)

    d = max(12.0, min(36.0, float(dot_size)))
    cy = yt + (yb - yt) * t
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, px(rx - d / 2.0), px(cy - d / 2.0), px(d), px(d))
    dot.name = f"{prefix}dot"
    _set_solid_alpha(dot, str(dot_color), 1.0)
    dot.line.fill.background()
    set_outer_shadow(dot, None)
    place_z(slide, dot, z, behind_cursor=behind_cursor)
    return [conn, dot]


def _as_display_text(val: Any, *, field_name: str = "") -> str:
    """将标量值转为展示文本：仅 None 视为空，保留数字 0 / 0.0，严禁将 list/dict/bool 等容器误转成字面量字符串。"""
    if val is None:
        return ""
    if isinstance(val, (bool, list, dict, set, tuple)):
        who = f"字段 {field_name} " if field_name else ""
        raise ValueError(f"{who}类型无效（期望文本或数值，实得 {type(val).__name__}：{val!r}）")
    return str(val).strip()


def _require_text_str(val: Any, desc: str) -> str:
    """要求严格为非空字符串（用于 action/label 等文本必填项，拒绝空列表/字典/布尔/纯空串）。"""
    if not isinstance(val, str) or not val.strip():
        raise ValueError(f"{desc}必须为非空文本（实得 {type(val).__name__}：{val!r}）")
    return val.strip()


def _require_metric_value(val: Any, desc: str) -> str:
    """要求为非空文本或非 bool 数值（保留 0 / 0.0，拒绝空列表/字典/布尔/None）。"""
    if isinstance(val, bool) or val is None:
        raise ValueError(f"{desc}必须为非空文本或数值（实得 {type(val).__name__}：{val!r}）")
    if isinstance(val, (int, float)):
        return str(val)
    if isinstance(val, str) and val.strip():
        return val.strip()
    raise ValueError(f"{desc}必须为非空文本或数值（实得 {type(val).__name__}：{val!r}）")


def _tag_shape_descr(shape: Any, descr: str) -> None:
    """为原生形状写入前缀无关的 ECMA-376 cNvPr/@descr 语义标签，防止自定义 prefix 绕过内容核验。"""
    c_nv_pr = shape._element.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
    if c_nv_pr is not None:
        c_nv_pr.set("descr", descr)


def _image_source_size(image_path: Path) -> tuple[int, int]:
    with Image.open(image_path) as raw:
        im = ImageOps.exif_transpose(raw)
        return int(im.width), int(im.height)


def _cover_effective_source_size(src_w: int, src_h: int, target_w: int, target_h: int) -> tuple[int, int]:
    """计算按目标画幅 cover 裁切后的真实有效源图像素（防止 2560x720 超宽图被虚抬放大）。"""
    target_aspect = float(target_w) / max(1.0, float(target_h))
    eff_w = max(1, min(int(src_w), int(round(float(src_h) * target_aspect))))
    eff_h = max(1, min(int(src_h), int(round(float(src_w) / max(1e-6, target_aspect)))))
    return eff_w, eff_h


def _tag_picture_source_size(
    pic: Any,
    src_size: tuple[int, int],
    eff_size: tuple[int, int] | None = None,
) -> None:
    """将源图真实像素与有效裁切像素写入 ECMA-376 标准 cNvPr/@descr，供验收双维度核对。"""
    c_nv_pr = pic._element.find(f"./{{{NS_P}}}nvPicPr/{{{NS_P}}}cNvPr")
    if c_nv_pr is not None:
        tag = f"yf-src-size={src_size[0]}x{src_size[1]}"
        if eff_size is not None:
            tag += f";yf-eff-size={eff_size[0]}x{eff_size[1]}"
        c_nv_pr.set("descr", tag)


def _fit_cover_image_bytes(image_path: Path, target_w: int, target_h: int) -> bytes:
    """将全幅素材无变形裁切至目标比例，按真实有效裁切宽限制最高 2K（2560px）且绝不虚抬上采样。"""
    with Image.open(image_path) as raw:
        im = ImageOps.exif_transpose(raw)
        has_alpha = im.mode in ("RGBA", "LA") or ("transparency" in im.info)
        im = im.convert("RGBA" if has_alpha else "RGB")
        # 铺满裁切时按 min(源宽, 源高*目标宽高比) 限制有效宽，防止 2560x720 裁切出 1280x720 后再被拉大到 2560x1440
        eff_w, _ = _cover_effective_source_size(im.width, im.height, target_w, target_h)
        out_w = max(1, min(2560, eff_w))
        out_h = max(1, round(out_w * target_h / max(1, target_w)))
        fitted = ImageOps.fit(im, (out_w, out_h), method=Image.Resampling.LANCZOS, centering=(0.5, 0.5))
        buf = BytesIO()
        if has_alpha:
            fitted.save(buf, format="PNG", optimize=True, compress_level=9)
        else:
            fitted.save(buf, format="JPEG", quality=85, optimize=True, progressive=True)
        return buf.getvalue()


def add_stage_anchor(
    slide: Any,
    canvas: tuple[float, float],
    image_path: Path,
    *,
    state: str = "stage",
    corner: str = "bottom_right",
    bounds: tuple[float, float, float, float] | None = None,
    aspect_mode: str = "contain",
    scrim_alpha: float = 0.0,
    scrim_color: str = "0D131F",
    scrim_direction: str = "top",
    name: str = "!!stage-visual",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
    cache: dict[str, bytes] | None = None,
) -> list[Any]:
    """三幕式主视觉舞台锚点：hidden（底外预埋）→ stage（舞台升起）→ corner（角落停泊）→ fullbleed（全出血）。"""
    w, h = float(canvas[0]), float(canvas[1])
    st = str(state or "stage").strip().lower()
    if bounds is not None:
        bx, by, bw, bh = (float(v) for v in bounds)
    elif st == "hidden":
        bw, bh = w * 0.88, h * 0.62
        bx, by = (w - bw) * 0.5, h * 1.04
    elif st == "corner":
        bw, bh = w * 0.42, h * 0.44
        m_x, m_y = w * 0.045, h * 0.055
        c_l = str(corner or "bottom_right").strip().lower()
        bx = m_x if "left" in c_l else (w - bw - m_x)
        by = m_y if "top" in c_l else (h - bh - m_y)
    elif st == "fullbleed":
        bx, by, bw, bh = 0.0, 0.0, w, h
    else:
        bw, bh = w * 0.90, h * 0.64
        bx, by = (w - bw) * 0.5, h * 0.36

    mode_l = str(aspect_mode or ("cover" if st == "fullbleed" else "contain")).strip().lower()
    if st == "fullbleed":
        mode_l = "cover"

    created: list[Any] = []
    src_size = _image_source_size(image_path)
    if mode_l == "cover":
        ckey = f"stage_cover:{image_path}:{round(bw)}x{round(bh)}"
        if cache is not None and ckey in cache:
            blob = cache[ckey]
        else:
            blob = _fit_cover_image_bytes(image_path, max(160, round(bw)), max(120, round(bh)))
            if cache is not None:
                cache[ckey] = blob
        pic = slide.shapes.add_picture(BytesIO(blob), px(bx), px(by), px(bw), px(bh))
    else:
        iw, ih = src_size
        scale = min(bw / max(1, iw), bh / max(1, ih))
        fw, fh = iw * scale, ih * scale
        fx = bx + (bw - fw) * 0.5
        fy = by + (bh - fh) * (1.0 if st == "stage" else 0.5)
        pic = slide.shapes.add_picture(str(image_path), px(fx), px(fy), px(fw), px(fh))

    pic.name = name
    eff_size = _cover_effective_source_size(src_size[0], src_size[1], max(160, round(bw)), max(120, round(bh))) if mode_l == "cover" else src_size
    _tag_picture_source_size(pic, src_size, eff_size)
    set_outer_shadow(pic, None)
    place_z(slide, pic, z, behind_cursor=behind_cursor)
    created.append(pic)

    if st in ("stage", "fullbleed") and float(scrim_alpha) > 0.01:
        scrim = add_gradient_scrim(
            slide, (0.0, 0.0, w, h),
            color_hex=scrim_color, peak_alpha=float(scrim_alpha),
            direction=scrim_direction, name=f"{name}-scrim", z=z, behind_cursor=behind_cursor,
        )
        created.append(scrim)
    return created


def add_accordion_deck(
    slide: Any,
    canvas: tuple[float, float],
    *,
    state: str = "open",
    side: str = "right",
    count: int = 3,
    cards: list[dict[str, Any]] | None = None,
    area: tuple[float, float, float, float] | None = None,
    gap: float = 22.0,
    radius: float = 0.08,
    fill_hex: str = "FFFFFF",
    border_hex: str = "D9DCE2",
    title_color: str = "182130",
    body_color: str = "4F5359",
    shadow: str | None = None,
    shadow_tint: str = "040915",
    prefix: str = "!!acc-card-",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """底外预埋叠卡手风琴（Hub 页 stowed 紧凑堆叠在底边外 ↔ Spoke 详情页 open 纵向扇开，支持 side='left' 自动镜像）。"""
    w, h = float(canvas[0]), float(canvas[1])
    items = list(cards) if cards else [{} for _ in range(max(2, min(5, int(count))))]
    n = len(items)
    side_l = str(side or "right").strip().lower()
    if area is not None:
        ax, ay, aw, ah = (float(v) for v in area)
    elif side_l == "left":
        ax, ay, aw, ah = w * 0.06, h * 0.18, w * 0.44, h * 0.68
    else:
        ax, ay, aw, ah = w * 0.50, h * 0.18, w * 0.44, h * 0.68

    g = max(8.0, float(gap))
    card_h = max(80.0, (ah - g * max(0, n - 1)) / max(1, n))
    st = str(state or "open").strip().lower()
    is_stowed = st in ("stowed", "closed", "hidden")
    created: list[Any] = []

    for i, card in enumerate(items):
        cy = (h * 1.04 + i * 24.0) if is_stowed else (ay + i * (card_h + g))
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(ax), px(cy), px(aw), px(card_h))
        sh.name = f"{prefix}{i + 1}"
        try:
            sh.adjustments[0] = max(0.02, min(0.35, float(radius)))
        except Exception:
            pass
        _set_solid_alpha(sh, str(card.get("fill") or fill_hex), 1.0)
        b_hex = str(card.get("border") or border_hex).lstrip("#")
        if b_hex:
            sh.line.color.rgb = RGBColor.from_string(b_hex)
            sh.line.width = Pt(1.0)
        else:
            sh.line.fill.background()
        if not is_stowed and shadow:
            set_outer_shadow(sh, shadow, tint_hex=shadow_tint)
        else:
            set_outer_shadow(sh, None)

        title_txt = str(card.get("title") or "").strip()
        body_txt = str(card.get("body") or "").strip()
        if title_txt or body_txt:
            tf = sh.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = px(28)
            tf.margin_right = px(26)
            tf.margin_top = px(16)
            tf.margin_bottom = px(16)
            p0 = tf.paragraphs[0]
            p0.alignment = PP_ALIGN.LEFT
            if title_txt:
                r0 = p0.add_run()
                r0.text = title_txt
                r0.font.name = "Microsoft YaHei"
                r0.font.size = Pt(18)
                r0.font.bold = True
                r0.font.color.rgb = RGBColor.from_string(str(card.get("title_color") or title_color).lstrip("#"))
            if body_txt:
                p1 = tf.add_paragraph() if title_txt else p0
                p1.alignment = PP_ALIGN.LEFT
                p1.space_before = Pt(6 if title_txt else 0)
                r1 = p1.add_run()
                r1.text = body_txt
                r1.font.name = "Microsoft YaHei"
                r1.font.size = Pt(14)
                r1.font.color.rgb = RGBColor.from_string(str(card.get("body_color") or body_color).lstrip("#"))

        place_z(slide, sh, z, behind_cursor=behind_cursor)
        created.append(sh)
    return created


def add_parallax_frame(
    slide: Any,
    canvas: tuple[float, float],
    image_path: Path,
    *,
    state: str = "full",
    frame_margin: float = 0.085,
    scrim_alpha: float = 0.28,
    scrim_direction: str = "bottom",
    scrim_color: str = "0D131F",
    rim_color: str | None = None,
    rim_pt: float = 1.2,
    shadow_tint: str = "040915",
    name: str = "!!pframe-main",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
    cache: dict[str, bytes] | None = None,
) -> list[Any]:
    """正交轴全出血视差 & 框景扩满收束（强制底层 Z 轴与可选 WCAG 护字渐变层，根治半程遮字与串味）。"""
    w, h = float(canvas[0]), float(canvas[1])
    st = str(state or "full").strip().lower()
    m = max(0.03, min(0.22, float(frame_margin)))
    if st == "framed":
        bx, by, bw, bh = w * m, h * m, w * (1.0 - 2.0 * m), h * (1.0 - 2.0 * m)
    elif st == "off_right":
        bx, by, bw, bh = w * 1.02, 0.0, w, h
    elif st == "off_left":
        bx, by, bw, bh = -w * 1.02, 0.0, w, h
    elif st == "off_top":
        bx, by, bw, bh = 0.0, -h * 1.02, w, h
    elif st == "off_bottom":
        bx, by, bw, bh = 0.0, h * 1.02, w, h
    else:
        bx, by, bw, bh = 0.0, 0.0, w, h

    src_size = _image_source_size(image_path)
    ckey = f"pframe_cover:{image_path}:{round(w)}x{round(h)}"
    if cache is not None and ckey in cache:
        blob = cache[ckey]
    else:
        blob = _fit_cover_image_bytes(image_path, round(w), round(h))
        if cache is not None:
            cache[ckey] = blob

    pic = slide.shapes.add_picture(BytesIO(blob), px(bx), px(by), px(bw), px(bh))
    pic.name = name
    _tag_picture_source_size(pic, src_size, _cover_effective_source_size(src_size[0], src_size[1], round(w), round(h)))
    if st == "framed":
        if rim_color and float(rim_pt) > 0.05:
            pic.line.color.rgb = RGBColor.from_string(str(rim_color).lstrip("#"))
            pic.line.width = Pt(float(rim_pt))
        set_outer_shadow(pic, "lens-soft", tint_hex=shadow_tint)
    else:
        set_outer_shadow(pic, None)
    place_z(slide, pic, z, behind_cursor=behind_cursor)

    created: list[Any] = [pic]
    if st in ("full", "framed") and float(scrim_alpha) > 0.01:
        scrim = add_gradient_scrim(
            slide, (bx, by, bw, bh),
            color_hex=scrim_color, peak_alpha=float(scrim_alpha),
            direction=scrim_direction, name=f"{name}-scrim", z=z, behind_cursor=behind_cursor,
        )
        created.append(scrim)
    return created


def add_parallax_pair(
    slide: Any,
    canvas: tuple[float, float],
    bg_image: Path,
    *,
    subject_image: Path | None = None,
    bg_scale: float = 1.14,
    bg_offset: tuple[float, float] = (0.0, 0.0),
    fg_box: tuple[float, float, float, float] | None = None,
    fg_offset: tuple[float, float] = (0.0, 0.0),
    fg_scale: float = 1.0,
    scrim_alpha: float = 0.0,
    scrim_color: str = "0D131C",
    scrim_direction: str = "left",
    prefix: str = "!!parallax-",
    z: str | int = "behind",
    behind_cursor: list[int] | None = None,
    cache: dict[str, bytes] | None = None,
) -> list[Any]:
    """零视频 120fps 双层视差 Morph 原语：超大底图平移 + 可选透明主体 PNG 微移/缩放（如高空客机穿云、冰山缓推）。"""
    w, h = float(canvas[0]), float(canvas[1])
    bs = max(1.02, min(1.50, float(bg_scale)))
    bw, bh = w * bs, h * bs
    bx = (w - bw) * 0.5 + float(bg_offset[0])
    by = (h - bh) * 0.5 + float(bg_offset[1])

    bg_src_size = _image_source_size(bg_image)
    bg_key = f"parallax_bg:{bg_image}:{round(bw)}x{round(bh)}"
    if cache is not None and bg_key in cache:
        bg_blob = cache[bg_key]
    else:
        bg_blob = _fit_cover_image_bytes(bg_image, min(2560, round(bw)), min(1440, round(bh)))
        if cache is not None:
            cache[bg_key] = bg_blob

    bg_pic = slide.shapes.add_picture(BytesIO(bg_blob), px(bx), px(by), px(bw), px(bh))
    bg_pic.name = f"{prefix}bg"
    _tag_picture_source_size(
        bg_pic, bg_src_size, _cover_effective_source_size(bg_src_size[0], bg_src_size[1], min(2560, round(bw)), min(1440, round(bh)))
    )
    set_outer_shadow(bg_pic, None)
    place_z(slide, bg_pic, z, behind_cursor=behind_cursor)
    created: list[Any] = [bg_pic]

    if subject_image is not None:
        fx, fy, fw, fh = fg_box or (w * 0.54, h * 0.26, w * 0.36, h * 0.44)
        fs = max(0.5, min(1.6, float(fg_scale)))
        sw, sh = fw * fs, fh * fs
        sx = fx + (fw - sw) * 0.5 + float(fg_offset[0])
        sy = fy + (fh - sh) * 0.5 + float(fg_offset[1])
        fg_key = f"parallax_fg:{subject_image}"
        if cache is not None and fg_key in cache:
            fg_blob = cache[fg_key]
        else:
            fg_blob = Path(subject_image).read_bytes()
            if cache is not None:
                cache[fg_key] = fg_blob
        fg_pic = slide.shapes.add_picture(BytesIO(fg_blob), px(sx), px(sy), px(sw), px(sh))
        fg_pic.name = f"{prefix}fg"
        set_outer_shadow(fg_pic, None)
        place_z(slide, fg_pic, z, behind_cursor=behind_cursor)
        created.append(fg_pic)

    if float(scrim_alpha) > 0.01:
        scrim = add_gradient_scrim(
            slide, (0.0, 0.0, w * 0.56, h),
            color_hex=scrim_color, peak_alpha=float(scrim_alpha),
            direction=scrim_direction, name=f"{prefix}scrim", z=z, behind_cursor=behind_cursor,
        )
        created.append(scrim)
    return created


def _make_fade_in_builder(spid: int, delay_ms: int, dur_ms: int = 600) -> Any:
    def _build(nid: Any) -> str:
        return (
            f'<p:par xmlns:p="{NS_P}"><p:cTn id="{nid()}" presetID="10" presetClass="entr" '
            f'presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect">'
            f'<p:stCondLst><p:cond delay="{max(0, int(delay_ms))}"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
            f'</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr>'
            f'<p:cTn id="{nid()}" dur="{max(200, int(dur_ms))}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
            f'</p:childTnLst></p:cTn></p:par>'
        )
    return _build


def add_visual_essay_finale(
    slide: Any,
    canvas: tuple[float, float],
    *,
    line1: str,
    line2: str,
    kicker: str = "",
    sub: str = "",
    tl: str = "",
    tr: str = "",
    bl: str = "",
    br: str = "",
    pocket: str = "mid_left",
    scrim_color: str = "0B1320",
    scrim_alpha: float = 0.38,
    text_color: str = "FFFFFF",
    muted_color: str = "D6DCE6",
    font_name: str = "Noto Sans SC",
    stagger: bool = True,
    base_delay_ms: int = 800,
    prefix: str = "!!essay-",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """电影随笔高光尾页（源自侯同学封神尾页解构 + 隐形护底补丁）：动态负空间口袋、双行轻重金句、四角画册框与四拍电影时序。"""
    from pptx.enum.text import PP_ALIGN

    w, h = float(canvas[0]), float(canvas[1])
    pk = str(pocket or "mid_left").strip().lower()
    # 动态负空间口袋：top_left 对应雪山蓝天、mid_left 对应飞机/鲸鱼、low_left 对应冰山水下
    y_anchor = {"top_left": 0.21, "mid_left": 0.34, "low_left": 0.48}.get(pk, 0.34)
    created: list[Any] = []

    # 1. 隐形局部护底（左主文区 + 左下角双保险，彻底防亮雪/白浪吞字，不染脏右侧意象主体）
    if float(scrim_alpha) > 0.01:
        scrim_main = add_gradient_scrim(
            slide, (0.0, 0.0, w * 0.54, h),
            color_hex=scrim_color, peak_alpha=float(scrim_alpha), mid_alpha=float(scrim_alpha) * 0.55,
            direction="left", name=f"{prefix}scrim-left", z="behind", behind_cursor=behind_cursor,
        )
        created.append(scrim_main)
        if bl:
            scrim_bl = add_gradient_scrim(
                slide, (0.0, h * 0.72, w * 0.50, h * 0.28),
                color_hex=scrim_color, peak_alpha=min(0.60, float(scrim_alpha) + 0.10),
                direction="bottom", name=f"{prefix}scrim-bl", z="behind", behind_cursor=behind_cursor,
            )
            created.append(scrim_bl)

    def _add_tb(name: str, x_px: float, y_px: float, w_px: float, h_px: float,
                txt: str, pt: float, *, bold: bool = False, color: str = text_color,
                align: Any = PP_ALIGN.LEFT) -> Any:
        tb = slide.shapes.add_textbox(px(x_px), px(y_px), px(w_px), px(h_px))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = txt
        _set_run_font(r, font_name)
        r.font.size = Pt(pt)
        r.font.bold = bold
        r.font.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
        created.append(tb)
        return tb

    # 2. 四角画册张力微框架（严格守住页眉/页脚投影安全字号 11.5pt 且位于 top<=9%H / top>=89%H）
    beat1_shapes: list[Any] = []
    if tl:
        beat1_shapes.append(_add_tb(f"{prefix}tl", w * 0.065, h * 0.055, w * 0.42, 40, tl, 11.5, color=muted_color))
    if tr:
        beat1_shapes.append(_add_tb(f"{prefix}tr", w * 0.76, h * 0.055, w * 0.175, 40, tr, 11.5, color=muted_color, align=PP_ALIGN.RIGHT))
    if bl:
        beat1_shapes.append(_add_tb(f"{prefix}bl", w * 0.065, h * 0.89, w * 0.44, 86, bl, 11.5, color=muted_color))
    if br:
        beat1_shapes.append(_add_tb(f"{prefix}br", w * 0.74, h * 0.905, w * 0.195, 44, br, 12.0, color=muted_color, align=PP_ALIGN.RIGHT))

    # 3. 双行字重反差金句（Line 1 细体起兴 + Line 2 粗体纯白落槌 + 可选 14pt 副文）
    cur_y = h * y_anchor
    left_x = w * 0.065
    col_w = w * 0.43
    if kicker:
        beat1_shapes.append(_add_tb(f"{prefix}kicker", left_x, cur_y, col_w, 42, kicker, 14.0, bold=False, color=muted_color))
        cur_y += 50.0
    sh_l1 = _add_tb(f"{prefix}line1", left_x, cur_y, col_w, 92, line1, 34.0, bold=False, color=muted_color)
    beat1_shapes.append(sh_l1)
    cur_y += 88.0
    sh_l2 = _add_tb(f"{prefix}line2", left_x, cur_y, col_w, 120, line2, 46.0, bold=True, color=text_color)
    cur_y += 126.0
    sh_sub = None
    if sub:
        sh_sub = _add_tb(f"{prefix}sub", left_x, cur_y, col_w, 120, sub, 14.5, bold=False, color=muted_color)

    # 4. 四拍电影级停顿入场（0.8s 四角+Kicker+Line1 → 1.5s Line2 粗体落位 → 2.2s 副文淡入）
    if stagger:
        d0 = max(0, int(base_delay_ms))
        builders = [_make_fade_in_builder(sh.shape_id, d0, 600) for sh in beat1_shapes]
        builders.append(_make_fade_in_builder(sh_l2.shape_id, d0 + 700, 620))
        if sh_sub is not None:
            builders.append(_make_fade_in_builder(sh_sub.shape_id, d0 + 1400, 700))
        append_slide_timing_effects(slide, builders)
    return created


_DEFENSE_SCENE_RE = re.compile(
    r"(?i)答辩|论文|毕设|毕业设计|开题|中期检查|中期汇报|结题|职业规划|大赛|竞赛|竞聘|述职|求职|面试|作品集|\b(?:thesis|defense|dissertation|interview|portfolio)\b"
)
_DECISION_SCENE_RE = re.compile(
    r"(?i)立项|预算|复盘|周报|月报|财报|经营|排期|架构评审|方案评审|需求评审|技术评审|排期评审|立项评审|评审会|"
    r"项目汇报|工作汇报|经营汇报|季度总结|年度总结|季度规划|年度规划|推进计划|"
    r"\b(?:okr|kpi|budget|launch\s+plan|q[1-4]\s*(?:review|plan|roadmap)|roadmap\s*review|project\s*proposal)\b"
)
_ESSAY_STRONG_RE = re.compile(
    r"(?i)发布会|新品发布|全球发布|春季发布|秋季发布|年度发布|品牌故事|演讲|盛典|\b(?:keynote|ted|manifesto|launch\s+event)\b"
)
_ESSAY_SCENE_RE = re.compile(
    r"(?i)发布会|新品发布|全球发布|演讲|分享|路演|品牌|盛典|愿景|故事|公益|纪录|\b(?:keynote|launch\s+event|ted|story|vision|manifesto)\b"
)


def infer_finale_mode(
    context_text: str,
    layer: dict[str, Any] | None = None,
    *,
    primary_title: str = "",
) -> tuple[str, str]:
    """按全稿主标题、内页语境与数据结构自主决策尾页模式，返回 (mode, reason)。

    mode ∈ {'decision', 'defense', 'essay'}：
    - decision：业务汇报/立项评审 → 拍板结论 + 统一发丝 Next Steps 行动单（防误套抒情鸡汤）
    - defense：答辩/竞赛/竞聘 → 行业意象 + 核心主张 + 3 项硬指标记忆锚
    - essay：公开演讲/发布会/品牌分享 → 电影随笔高光尾页
    """
    cfg = layer or {}
    explicit = str(cfg.get("mode") or "auto").strip().lower()
    if explicit in ("decision", "defense", "essay"):
        return explicit, "explicit"
    if cfg.get("actions"):
        return "decision", "has_actions_payload"
    if cfg.get("anchors"):
        return "defense", "has_anchors_payload"

    # 1. 全稿主标题优先定调（避免内页「架构突破」「方案拆解」反客为主劫持整场发布会或答辩）
    title = str(primary_title or "").strip()
    if title:
        if _DEFENSE_SCENE_RE.search(title):
            return "defense", "matched_primary_defense"
        if _DECISION_SCENE_RE.search(title):
            return "decision", "matched_primary_decision"
        if _ESSAY_STRONG_RE.search(title):
            return "essay", "matched_primary_essay"

    # 2. 结合全文语境综合判定（先保答辩，再判硬性业务 vs 强舞台信号）
    text = str(context_text or "")
    if _DEFENSE_SCENE_RE.search(text):
        return "defense", "matched_defense_scene"
    has_dec = bool(_DECISION_SCENE_RE.search(text))
    if _ESSAY_STRONG_RE.search(text) and not has_dec:
        return "essay", "matched_strong_essay"
    if has_dec:
        return "decision", "matched_decision_scene"
    if _ESSAY_SCENE_RE.search(text):
        return "essay", "matched_essay_scene"
    return "essay", "default_essay"


MAX_DEFENSE_ANCHORS = 3
MAX_DECISION_ACTIONS = 4
_METRIC_NUM_UNIT_RE = re.compile(r"^([-+]?\d+(?:[.,]\d+)?)(\s*[^\d\s].*)$")


def add_defense_anchor_finale(
    slide: Any,
    canvas: tuple[float, float],
    *,
    line1: str,
    line2: str,
    anchors: list[dict[str, str]] | None = None,
    kicker: str = "",
    identity: str = "",
    page_tag: str = "",
    scrim_color: str = "151311",
    scrim_alpha: float = 0.56,
    accent_hex: str = "E2855E",
    text_color: str = "F4EFE6",
    muted_color: str = "D2CBBF",
    font_name: str = "Noto Sans SC",
    stagger: bool = True,
    base_delay_ms: int = 380,
    prefix: str = "!!defense-",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """答辩/竞赛/竞聘记忆锚尾页：上半部核心主张 + 底部 3 项硬核成果记忆锚条，Q&A 挂屏 5-15 分钟锁死评委记忆点。"""
    from pptx.enum.text import PP_ALIGN

    w, h = float(canvas[0]), float(canvas[1])
    created: list[Any] = []

    if float(scrim_alpha) > 0.01:
        created.append(add_gradient_scrim(
            slide, (0.0, 0.0, w * 0.68, h),
            color_hex=scrim_color, peak_alpha=float(scrim_alpha), mid_alpha=float(scrim_alpha) * 0.55,
            direction="left", name=f"{prefix}scrim-left", z="behind", behind_cursor=behind_cursor,
        ))
        created.append(add_gradient_scrim(
            slide, (0.0, h * 0.56, w, h * 0.44),
            color_hex=scrim_color, peak_alpha=min(0.84, float(scrim_alpha) + 0.18),
            direction="bottom", name=f"{prefix}scrim-bottom", z="behind", behind_cursor=behind_cursor,
        ))

    def _add_tb(name: str, x_px: float, y_px: float, w_px: float, h_px: float,
                txt: str, pt: float, *, bold: bool = False, color: str = text_color,
                align: Any = PP_ALIGN.LEFT) -> Any:
        tb = slide.shapes.add_textbox(px(x_px), px(y_px), px(w_px), px(h_px))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = txt
        _set_run_font(r, font_name)
        r.font.size = Pt(pt)
        r.font.bold = bold
        r.font.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
        created.append(tb)
        return tb

    left_x = w * 0.065
    beat1: list[Any] = []
    cur_y = h * 0.16
    if kicker:
        beat1.append(_add_tb(f"{prefix}kicker", left_x, cur_y, w * 0.52, 42, kicker, 14.0, bold=True, color=accent_hex))
        cur_y += 54.0
    if line1:
        beat1.append(_add_tb(f"{prefix}line1", left_x, cur_y, w * 0.58, 72, line1, 30.0, bold=False, color=muted_color))
        cur_y += 74.0
    beat1.append(_add_tb(f"{prefix}line2", left_x, cur_y, w * 0.64, 128, line2, 48.0, bold=True, color=text_color))

    # 底部通栏硬核记忆锚条（1-3 项；严格校验元素类型与 value/label 必填字段，超额报错、保留数字 0）
    if anchors is None:
        raw_items: list[Any] = []
    elif not isinstance(anchors, list):
        raise ValueError(f"答辩记忆锚 anchors 须为列表，实得 {type(anchors).__name__}")
    else:
        raw_items = list(anchors)
    if len(raw_items) > MAX_DEFENSE_ANCHORS:
        dropped = [
            (_as_display_text(it.get("label")) or _as_display_text(it.get("value")) if isinstance(it, dict) else repr(it))
            or f"第{idx}项"
            for idx, it in enumerate(raw_items[MAX_DEFENSE_ANCHORS:], start=MAX_DEFENSE_ANCHORS + 1)
        ]
        raise ValueError(
            f"答辩记忆锚尾页最多承载 {MAX_DEFENSE_ANCHORS} 项指标，当前传入 {len(raw_items)} 项，"
            f"请精简或拆页展示以免丢弃：{'、'.join(dropped)}"
        )
    items: list[tuple[str, str]] = []
    for idx, it in enumerate(raw_items, start=1):
        if not isinstance(it, dict):
            raise ValueError(f"答辩记忆锚第 {idx} 项格式无效（期望对象，实得 {type(it).__name__}：{it!r}）")
        val_txt = _require_metric_value(it.get("value"), f"答辩记忆锚第 {idx} 项 value")
        lbl_txt = _require_text_str(it.get("label"), f"答辩记忆锚第 {idx} 项 label")
        items.append((val_txt, lbl_txt))
    beat2: list[Any] = []
    if not items:
        empty_mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(left_x), px(h * 0.61), px(w * 0.87), px(h * 0.22))
        empty_mark.name = f"{prefix}anchors-empty"
        _tag_shape_descr(empty_mark, "yf-finale=defense;role=anchors-empty")
        _set_solid_alpha(empty_mark, scrim_color, 0.50)
        empty_mark.line.fill.background()
        place_z(slide, empty_mark, "behind", behind_cursor=behind_cursor)
        created.append(empty_mark)
    else:
        bar_x, bar_y, bar_w, bar_h = left_x, h * 0.61, w * 0.87, h * 0.22
        panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(bar_x), px(bar_y), px(bar_w), px(bar_h))
        panel.name = f"{prefix}anchor-bar"
        _tag_shape_descr(panel, "yf-finale=defense;role=anchor-bar")
        panel.adjustments[0] = 0.08
        _set_solid_alpha(panel, scrim_color, 0.82)
        panel.line.color.rgb = RGBColor.from_string("4A443D")
        panel.line.width = Pt(0.9)
        set_outer_shadow(panel, None)
        place_z(slide, panel, "behind", behind_cursor=behind_cursor)
        created.append(panel)
        # 暗底锚条顶部 1px 极细受光高光线，提升 Apple Keynote 级面板浮起质感
        bar_rim = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(bar_x + 18), px(bar_y + 1), px(bar_w - 36), px(1.2))
        bar_rim.name = f"{prefix}bar-rim"
        _set_solid_alpha(bar_rim, "FFFFFF", 0.14)
        bar_rim.line.fill.background()
        set_outer_shadow(bar_rim, None)
        created.append(bar_rim)

        col_w = bar_w / len(items)
        for idx, (val_txt, lbl_txt) in enumerate(items):
            cx = bar_x + idx * col_w
            if idx > 0:
                div = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, px(cx), px(bar_y + bar_h * 0.20), px(1.5), px(bar_h * 0.60)
                )
                div.name = f"{prefix}div-{idx}"
                _set_solid_alpha(div, "FFFFFF", 0.16)
                div.line.fill.background()
                created.append(div)
            # 数值与单位同基线级联：大号数字 36pt + 紧贴小号单位 18pt（保持整框纯文本与原 val_txt 逐字一致）
            m_nu = _METRIC_NUM_UNIT_RE.match(val_txt)
            if m_nu and len(m_nu.group(2).strip()) <= 6:
                tb_v = slide.shapes.add_textbox(px(cx + 36), px(bar_y + 32), px(col_w - 64), px(82))
                tb_v.name = f"{prefix}val-{idx}"
                tf_v = tb_v.text_frame
                tf_v.word_wrap = True
                tf_v.margin_left = tf_v.margin_right = tf_v.margin_top = tf_v.margin_bottom = 0
                p_v = tf_v.paragraphs[0]
                p_v.alignment = PP_ALIGN.LEFT
                r_num = p_v.add_run()
                r_num.text = m_nu.group(1)
                _set_run_font(r_num, font_name)
                r_num.font.size = Pt(36.0)
                r_num.font.bold = True
                r_num.font.color.rgb = RGBColor.from_string(accent_hex.lstrip("#").upper())
                r_unit = p_v.add_run()
                r_unit.text = m_nu.group(2)
                _set_run_font(r_unit, font_name)
                r_unit.font.size = Pt(18.0)
                r_unit.font.bold = True
                r_unit.font.color.rgb = RGBColor.from_string(muted_color.lstrip("#").upper())
                created.append(tb_v)
            else:
                tb_v = _add_tb(
                    f"{prefix}val-{idx}", cx + 36, bar_y + 34, col_w - 64, 78,
                    val_txt, 34.0, bold=True, color=accent_hex,
                )
            _tag_shape_descr(tb_v, f"yf-finale=defense;role=val;idx={idx}")
            beat2.append(tb_v)
            tb_l = _add_tb(
                f"{prefix}lbl-{idx}", cx + 36, bar_y + 122, col_w - 64, 74,
                lbl_txt, 14.5, bold=False, color=text_color,
            )
            _tag_shape_descr(tb_l, f"yf-finale=defense;role=lbl;idx={idx}")
            beat2.append(tb_l)

    if identity:
        beat2.append(_add_tb(f"{prefix}id", left_x, h * 0.895, w * 0.66, 48, identity, 12.5, color=muted_color))
    if page_tag:
        beat2.append(_add_tb(
            f"{prefix}pg", w * 0.78, h * 0.895, w * 0.155, 48, page_tag, 12.5, color=muted_color, align=PP_ALIGN.RIGHT
        ))

    if stagger:
        d0 = max(0, int(base_delay_ms))
        builders = [_make_fade_in_builder(sh.shape_id, d0, 480) for sh in beat1]
        builders.extend(_make_fade_in_builder(sh.shape_id, d0 + 480, 520) for sh in beat2)
        append_slide_timing_effects(slide, builders)
    return created


def add_decision_action_finale(
    slide: Any,
    canvas: tuple[float, float],
    *,
    headline: str,
    summary: str = "",
    actions: list[dict[str, str]] | None = None,
    kicker: str = "NEXT STEPS · DECISION",
    footer: str = "",
    polarity: str = "light",
    bg_hex: str = "F5F5F7",
    surface_hex: str = "FFFFFF",
    ink_hex: str = "1D1D1F",
    muted_hex: str = "525257",
    accent_fill: str = "0062CE",
    accent_text: str = "0062CE",
    shadow_tint: str | None = None,
    font_name: str = "Noto Sans SC",
    stagger: bool = False,
    prefix: str = "!!decision-",
    behind_cursor: list[int] | None = None,
) -> list[Any]:
    """业务汇报/立项评审决策单尾页（Apple HIG 统一面板发丝线）：左拍板结论 + 右 3-4 行行动项（动作/负责人/节点），绝不误套鸡汤风景。"""
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

    w, h = float(canvas[0]), float(canvas[1])
    is_dark = str(polarity or "light").strip().lower() == "dark"
    created: list[Any] = []

    # 1. 纯净底色铺底（确保原生 WCAG 对比度可精确核验）
    bg_rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, px(w), px(h))
    bg_rect.name = f"{prefix}bg"
    bg_rect.fill.solid()
    bg_rect.fill.fore_color.rgb = RGBColor.from_string(bg_hex.lstrip("#").upper())
    bg_rect.line.fill.background()
    set_outer_shadow(bg_rect, None)
    place_z(slide, bg_rect, "behind", behind_cursor=behind_cursor)
    created.append(bg_rect)

    def _add_tb(name: str, x_px: float, y_px: float, w_px: float, h_px: float,
                txt: str, pt: float, *, bold: bool = False, color: str = ink_hex,
                align: Any = PP_ALIGN.LEFT) -> Any:
        tb = slide.shapes.add_textbox(px(x_px), px(y_px), px(w_px), px(h_px))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = txt
        _set_run_font(r, font_name)
        r.font.size = Pt(pt)
        r.font.bold = bold
        r.font.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
        created.append(tb)
        return tb

    # 2. 左侧核心拍板结论区（顶部主色精密强调短线）
    lx = w * 0.06
    lw = w * 0.36
    accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(lx), px(h * 0.132), px(56.0), px(4.5))
    accent_bar.name = f"{prefix}accent-bar"
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = RGBColor.from_string(accent_fill.lstrip("#").upper())
    accent_bar.line.fill.background()
    set_outer_shadow(accent_bar, None)
    created.append(accent_bar)

    _add_tb(f"{prefix}kicker", lx, h * 0.16, lw, 42, kicker, 14.0, bold=True, color=accent_text)
    _add_tb(f"{prefix}headline", lx, h * 0.225, lw, 240, headline, 34.0, bold=True, color=ink_hex)
    if summary:
        _add_tb(f"{prefix}summary", lx, h * 0.50, lw, 220, summary, 15.0, bold=False, color=muted_hex)
    if footer:
        _add_tb(f"{prefix}footer", lx, h * 0.895, w * 0.88, 44, footer, 12.0, color=muted_hex)

    # 3. 逐项严格校验行动项类型与必填字段：拒绝静默丢弃噪声项或无动作项，超额报错、保留数字 0
    if actions is None:
        raw_rows: list[Any] = []
    elif not isinstance(actions, list):
        raise ValueError(f"业务决策尾页 actions 须为列表，实得 {type(actions).__name__}")
    else:
        raw_rows = list(actions)
    if len(raw_rows) > MAX_DECISION_ACTIONS:
        dropped = [
            (_as_display_text(it.get("action")) if isinstance(it, dict) else repr(it)) or f"第{idx}项"
            for idx, it in enumerate(raw_rows[MAX_DECISION_ACTIONS:], start=MAX_DECISION_ACTIONS + 1)
        ]
        raise ValueError(
            f"业务决策尾页最多承载 {MAX_DECISION_ACTIONS} 条行动项，当前传入 {len(raw_rows)} 条，"
            f"请精简或拆页展示以免丢弃：{'、'.join(dropped)}"
        )
    rows: list[tuple[str, str, str, str]] = []
    for idx, it in enumerate(raw_rows, start=1):
        if not isinstance(it, dict):
            raise ValueError(f"业务决策尾页第 {idx} 条行动项格式无效（期望对象，实得 {type(it).__name__}：{it!r}）")
        act_txt = _require_text_str(it.get("action"), f"业务决策尾页第 {idx} 条行动项 action")
        owner_txt = _as_display_text(it.get("owner"), field_name=f"第 {idx} 条 owner")
        due_txt = _as_display_text(it.get("due"), field_name=f"第 {idx} 条 due")
        tag_txt = _as_display_text(it.get("tag"), field_name=f"第 {idx} 条 tag")
        rows.append((act_txt, owner_txt, due_txt, tag_txt))

    # 右侧 Apple HIG 统一面板 + 发丝分隔线承载行动项（随境柔影，告别硬编码冷蓝）
    px_x, px_y, px_w, px_h = w * 0.455, h * 0.155, w * 0.485, h * 0.68
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, px(px_x), px(px_y), px(px_w), px(px_h))
    panel.name = f"{prefix}panel" if rows else f"{prefix}panel-empty"
    _tag_shape_descr(panel, "yf-finale=decision;role=panel" if rows else "yf-finale=decision;role=panel-empty")
    panel.adjustments[0] = 0.045
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor.from_string(surface_hex.lstrip("#").upper())
    panel.line.color.rgb = RGBColor.from_string("36322E" if is_dark else "E2E0DC")
    panel.line.width = Pt(0.8)
    set_outer_shadow(panel, "lens-soft", tint_hex=_derive_shadow_tint(bg_hex, shadow_tint))
    place_z(slide, panel, "behind", behind_cursor=behind_cursor)
    created.append(panel)
    if is_dark:
        panel_rim = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(px_x + 20), px(px_y + 1), px(px_w - 40), px(1.2))
        panel_rim.name = f"{prefix}panel-rim"
        _set_solid_alpha(panel_rim, "FFFFFF", 0.14)
        panel_rim.line.fill.background()
        set_outer_shadow(panel_rim, None)
        created.append(panel_rim)

    if not rows:
        tb_empty = _add_tb(
            f"{prefix}empty-note", px_x + 48, px_y + px_h * 0.40, px_w - 96, 120,
            "未提供有效行动项（需 1–4 条含具体动作的行动条目）。", 16.0, color=muted_hex,
        )
        _tag_shape_descr(tb_empty, "yf-finale=decision;role=empty-note")
        return created

    row_h = px_h / len(rows)
    anim_targets: list[tuple[int, Any]] = []
    for idx, (act_txt, owner, due, tag) in enumerate(rows):
        ry = px_y + idx * row_h
        if idx > 0:
            line = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, px(px_x + 36), px(ry), px(px_w - 72), px(1.2)
            )
            line.name = f"{prefix}hairline-{idx}"
            _set_solid_alpha(line, "FFFFFF" if is_dark else "000000", 0.12 if is_dark else 0.08)
            line.line.fill.background()
            created.append(line)

        meta_parts = [p for p in (f"负责：{owner}" if owner else "", f"节点：{due}" if due else "") if p]
        meta_txt = "  ·  ".join(meta_parts)

        text_w = px_w - (236 if tag else 84)
        sh_act = _add_tb(f"{prefix}act-{idx}", px_x + 40, ry + row_h * 0.22, text_w, 72, act_txt, 17.5, bold=True, color=ink_hex)
        _tag_shape_descr(sh_act, f"yf-finale=decision;role=act;idx={idx}")
        anim_targets.append((idx, sh_act))
        if meta_txt:
            sh_meta = _add_tb(f"{prefix}meta-{idx}", px_x + 40, ry + row_h * 0.58, text_w, 46, meta_txt, 14.0, color=muted_hex)
            _tag_shape_descr(sh_meta, f"yf-finale=decision;role=meta;idx={idx}")
            anim_targets.append((idx, sh_meta))
        if tag:
            pill = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, px(px_x + px_w - 178), px(ry + row_h * 0.30), px(138), px(52)
            )
            pill.name = f"{prefix}tag-{idx}"
            _tag_shape_descr(pill, f"yf-finale=decision;role=tag;idx={idx}")
            pill.adjustments[0] = 0.25
            # 仅首条最高优状态使用主色高亮，其余保持冷静中性灰（遵循 Apple HIG 克制用色原则）
            is_hi = idx == 0
            pill.fill.solid()
            pill.fill.fore_color.rgb = RGBColor.from_string(
                (accent_fill if is_hi else ("2F2B27" if is_dark else "ECEAE6")).lstrip("#").upper()
            )
            pill.line.fill.background()
            tf = pill.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = tag
            _set_run_font(r, font_name)
            r.font.size = Pt(14.0)
            r.font.bold = True
            r.font.color.rgb = RGBColor.from_string(
                ("FFFFFF" if is_hi else ("E6E2DC" if is_dark else ink_hex)).lstrip("#").upper()
            )
            created.append(pill)
            anim_targets.append((idx, pill))

    if stagger and anim_targets:
        append_slide_timing_effects(
            slide,
            [_make_fade_in_builder(sh.shape_id, 140 + row_idx * 130, 360) for row_idx, sh in anim_targets],
        )
    return created
