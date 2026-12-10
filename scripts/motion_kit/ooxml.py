"""高清 120fps 友好的原生 OOXML 动效几何与材质原语。"""
from __future__ import annotations

from io import BytesIO
import math
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageOps
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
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
        '<a:outerShdw blurRad="381000" dist="0" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="48000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "lens-soft": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="304800" dist="101600" dir="10800000" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="36000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "text-subtle": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="152400" dist="25400" dir="5400000" algn="ctr">'
        '<a:srgbClr val="{tint}"><a:alpha val="32000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    ),
    "fan-fold": (
        f'<a:effectLst xmlns:a="{NS_A}">'
        '<a:outerShdw blurRad="292100" dist="38100" dir="2700000" sx="104000" sy="104000" algn="ctr" rotWithShape="1">'
        '<a:srgbClr val="{tint}"><a:alpha val="26000"/></a:srgbClr>'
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
    stroke_pt: float = 1.6,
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
    if stroke_pt > 0:
        arc.line.fill.background()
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
    size: int = 1280,
    *,
    inner_ratio: float = 0.34,
    gap_deg: float = 4.5,
    accent_hex: str = "B84A27",
    hub_hex: str = "151311",
) -> bytes:
    """一次性将 2–4 张高清主题图合成为 1 张抗锯齿多扇区复合透明轮盘 PNG（全稿共享 1 份媒体流，120fps 零卡顿）。"""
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
    buf = BytesIO()
    out_im.save(buf, format="PNG", optimize=True)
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
