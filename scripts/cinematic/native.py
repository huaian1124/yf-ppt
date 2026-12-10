"""构建原生视频层、过渡和分组时序。"""
from __future__ import annotations

from io import BytesIO
import sys
from types import SimpleNamespace

from lxml import etree
from PIL import Image
from pptx.oxml.shapes.connector import CT_Connector
from pptx.oxml.shapes.picture import CT_Picture

from common import ENGINE, NS, box, child, parse, shape_meta, shape_name, shapes, tag
from native_shapes import finite_numbers, next_shape_id, picture, select_shape, set_fill

sys.path.append(str(ENGINE))
from html_to_pptx import _apply_slide_timing, _insert_slide_motion_node


DESIGN = (1920, 1080)
FONTS = {"Microsoft YaHei UI", "Bahnschrift", "Consolas"}
MEDIA_TYPE = "http://schemas.microsoft.com/office/2007/relationships/media"
VIDEO_NAME = "电影级背景视频"
GLASS_NAME = "!!章节玻璃卡"


def to_emu(bounds, canvas):
    return tuple(round(value * canvas[i % 2] / DESIGN[i % 2]) for i, value in enumerate(bounds))


def geometry(bounds, canvas):
    if (not finite_numbers(bounds, {4}) or min(bounds[:2]) < 0 or min(bounds[2:]) <= 0
            or any(bounds[i] + bounds[i + 2] > DESIGN[i] for i in (0, 1))):
        raise ValueError("box 须为 1920×1080 画布内的 [x, y, w, h]。")
    return to_emu(bounds, canvas)


def anchors(slide):
    names = {}
    for node in shapes(slide.tree):
        name = shape_name(node)
        if name.startswith("!!"):
            if name in names:
                raise ValueError(f"第 {slide.number} 页 Morph 锚点重名 {name}。")
            names[name] = node.tag
    return names


def transition(slide, morph):
    prefix = "p159" if morph else "p14"
    alternate = etree.Element(tag("mc:AlternateContent"), nsmap={prefix: NS[prefix]})
    choice = child(alternate, "mc:Choice", Requires=prefix)
    effect = child(choice, "p:transition", spd="fast")
    effect.set(tag("p14:dur"), "550" if morph else "750")
    if morph:
        child(effect, "p159:morph", option="byObject")
    else:
        child(effect, "p14:prism", dir="r", isContent=1, isInverted=0)
    child(child(child(alternate, "mc:Fallback"), "p:transition", spd="fast"), "p:fade")
    _insert_slide_motion_node(SimpleNamespace(_element=slide.root), alternate, "transition")


def entrances(slide, selectors, fixed):
    if not 2 <= len(selectors) <= 5:
        raise ValueError(f"第 {slide.number} 页须指定 2–5 个入场组。")
    entries = []
    for i, selector in enumerate(selectors, 1):
        node = select_shape(slide, selector)
        if node.getparent() is not slide.tree or shape_name(node).startswith("!!") or node in fixed:
            raise ValueError(f"第 {slide.number} 页入场对象须为非固定的顶层内容组：{selector}")
        entries.append({"spid": int(shape_meta(node).get("id")), "order": i})
    if len({entry["spid"] for entry in entries}) != len(entries):
        raise ValueError(f"第 {slide.number} 页存在重复入场组。")
    _apply_slide_timing(SimpleNamespace(_element=slide.root), entries, {"enter": 280, "stagger": 65},
                        native_morph=True)


def set_text_style(node, font, spacing=None):
    if font not in FONTS:
        raise ValueError(f"未列入电影级字体清单：{font}")
    for run in node.iter(tag("a:r"), tag("a:fld")):
        props = run.find("a:rPr", NS)
        if props is None:
            props = etree.Element(tag("a:rPr"))
            run.insert(0, props)
        if spacing is not None:
            props.set("spc", str(spacing))
        for kind, face in (("latin", font), ("ea", "Microsoft YaHei UI"), ("cs", font)):
            family = props.find("a:" + kind, NS)
            if family is None:
                family = etree.Element(tag("a:" + kind))
                following = ("ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst")
                if kind == "ea":
                    following = following[1:]
                elif kind == "cs":
                    following = following[2:]
                later = next((item for item in props if item.tag in {tag("a:" + k) for k in following}), None)
                if later is None:
                    props.append(family)
                else:
                    later.addprevious(family)
            family.set("typeface", face)


def opaque_panel(slide, selector):
    panel = select_shape(slide, selector)
    if panel.tag != tag("p:sp"):
        raise ValueError(f"第 {slide.number} 页深蓝容器须为原生形状。")
    set_fill(panel, ["0B1E36"])
    line = panel.find("p:spPr/a:ln", NS)
    line.remove(line.find("a:noFill", NS))
    line.set("w", "12700")
    child(child(line, "a:solidFill"), "a:srgbClr", val="3B7AB8")
    effect = panel.find("p:style/a:effectRef", NS)
    if effect is not None:
        effect.set("idx", "0")


def text_boxes(slide, selectors=()):
    nodes = {node for node in slide.tree if next(node.iter(tag("a:t")), None) is not None}
    for selector in selectors:
        node = select_shape(slide, selector)
        while node.getparent() is not slide.tree:
            node = node.getparent()
        nodes.add(node)
    return [bounds for node in nodes if (bounds := box(node))]


def avoid_hole(slide, bounds, canvas, selectors):
    x, y, w, h = to_emu(bounds, canvas)
    pad = to_emu((8, 8), canvas)
    for left, top, width, height in text_boxes(slide, selectors):
        if (left < x + w + pad[0] and x - pad[0] < left + width
                and top < y + h + pad[1] and y - pad[1] < top + height):
            raise ValueError(f"第 {slide.number} 页文字或标识与章节镂空相交，请调整对象大小或位置。")


def divider(slide, spec, canvas):
    y, (left, right) = spec["y"], spec["span"]
    l, line_y, r, _ = to_emu((left, y, right, 0), canvas)
    if not (0 <= l < r <= canvas[0] and 0 <= line_y <= canvas[1]):
        raise ValueError(f"第 {slide.number} 页虚线坐标超出画布。")
    if "replace" in spec:
        old = select_shape(slide, spec["replace"])
        if old.tag != tag("p:cxnSp") or old.getparent() is not slide.tree:
            raise ValueError("可替换的虚线须为顶层原生连接线。")
        slide.tree.remove(old)
    gap_x, gap_y = to_emu((16, 5), canvas)
    blocked = sorted((x - gap_x, x + w + gap_x)
                     for x, t, w, h in text_boxes(slide, spec.get("labels", []))
                     if t - gap_y <= line_y <= t + h + gap_y and x + w + gap_x > l and x - gap_x < r)
    bottom = next((node for node in slide.tree if node.tag == tag("p:pic") and shape_name(node) == GLASS_NAME), None)
    layer = slide.tree.index(bottom) + 1 if bottom is not None else 2
    for start, end in [*blocked, (r, r)]:
        stop = min(start, r)
        if stop > l:
            node = CT_Connector.new_cxnSp(next_shape_id(slide), "分隔虚线", "line", l, line_y, stop - l, 0,
                                          False, False)
            style = child(node.find("p:spPr", NS), "a:ln", w=9525)
            child(child(style, "a:solidFill"), "a:srgbClr", val="1D5B9B")
            child(style, "a:prstDash", val="dash")
            node.find("p:style/a:effectRef", NS).set("idx", "0")
            slide.tree.insert(layer, node)
        l = max(l, end)


def hardware(slide, spec, canvas, data, link):
    with Image.open(BytesIO(data)) as image:
        if image.format != "PNG" or image.convert("RGBA").getchannel("A").getextrema() != (0, 255):
            raise ValueError("独立硬件图须为包含透明背景和完整不透明主体的 PNG。")
    node = picture(slide, "硬件主视觉", link(data)[0], geometry(spec["box"], canvas))
    if spec.get("alt"):
        shape_meta(node).set("descr", spec["alt"])
    last = slide.tree.find("p:extLst", NS)
    if last is not None:
        last.addprevious(node)
    else:
        slide.tree.append(node)


def movie(slide, canvas, video_id, media_id, poster_id, *, delayed_entrances=None):
    spid = next_shape_id(slide)
    node = CT_Picture.new_video_pic(spid, VIDEO_NAME, video_id, media_id, poster_id, 0, 0, *canvas)
    slide.tree.insert(2, node)
    extra_nodes = []
    next_id = [7]

    def _nid():
        val = next_id[0]
        next_id[0] += 1
        return val

    for ent in (delayed_entrances or ()):
        target_spid = int(ent["spid"])
        delay = max(0, int(ent.get("delay_ms", 900)))
        dur = max(120, min(2000, int(ent.get("dur_ms", 850))))
        extra_nodes.append(
            f'<p:par><p:cTn id="{_nid()}" presetID="10" presetClass="entr" presetSubtype="0" '
            f'fill="hold" grpId="0" nodeType="withEffect">'
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{_nid()}" dur="1" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'<p:tgtEl><p:spTgt spid="{target_spid}"/></p:tgtEl>'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:to><p:strVal val="visible"/></p:to></p:set>'
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr>'
            f'<p:cTn id="{_nid()}" dur="{dur}"/>'
            f'<p:tgtEl><p:spTgt spid="{target_spid}"/></p:tgtEl>'
            f'</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>'
        )
    timing = parse(f"""<p:timing xmlns:p="{NS['p']}"><p:tnLst><p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
        <p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
          <p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>
            <p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst>
            <p:childTnLst><p:par><p:cTn id="4" presetID="1" presetClass="mediacall" presetSubtype="0"
              fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst>
              <p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>
                <p:cTn id="5" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
              </p:cBhvr></p:cmd></p:childTnLst>
            </p:cTn></p:par>{''.join(extra_nodes)}</p:childTnLst>
          </p:cTn></p:par>
        </p:childTnLst></p:cTn></p:seq>
        <p:video><p:cMediaNode mute="1" showWhenStopped="1">
          <p:cTn id="6" dur="indefinite" repeatCount="indefinite" display="0">
            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
          </p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
        </p:cMediaNode></p:video>
      </p:childTnLst></p:cTn>
    </p:par></p:tnLst></p:timing>""".encode("utf-8"))
    _insert_slide_motion_node(SimpleNamespace(_element=slide.root), timing, "timing")
