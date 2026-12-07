"""把现有 PPTX 改写为带原生 Morph 的新文件。"""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile
from types import SimpleNamespace
from zipfile import BadZipFile

from lxml import etree

from common import (
    ENGINE, NS, box, child, emit, is_full_canvas, json_in, protect_output, read_package, relationships_part, rels,
    shape_meta, shape_name, shape_transform, shapes, slides_in_order, tag, write_package, xml_bytes,
)
from native_shapes import (
    ANCHOR_CARD, ANCHOR_LINE, ANCHOR_PAGE, ANCHOR_PILL, ANCHOR_PROGRESS, ANCHOR_RING, ANCHOR_RULE,
    Media, finite_numbers, lift_anchor, picture, rectangle, replace_blip, select_shape, set_fill,
)
from ring import make_ring
from verify import verify_files

sys.path.append(str(ENGINE))
from html_to_pptx import _apply_slide_timing, _apply_slide_transition


def page_value(mapping, number, default=None):
    return mapping.get(str(number), mapping.get("default", default))


def page_map(mapping, number):
    return {**mapping.get("default", {}), **mapping.get(str(number), {})}


def reset_motion(slide):
    namespaces = dict(slide.root.nsmap)
    for key in ("mc", "p14"):
        if key in namespaces and namespaces[key] != NS[key]:
            raise ValueError(f"第 {slide.number} 页的 {key} 命名空间前缀冲突。")
        namespaces[key] = NS[key]
    root = etree.Element(slide.root.tag, nsmap=namespaces)
    root.attrib.update(slide.root.attrib)
    ignorable = root.get(tag("mc:Ignorable"), "").split()
    if "p14" not in ignorable:
        root.set(tag("mc:Ignorable"), " ".join([*ignorable, "p14"]))
    root.extend(list(slide.root))
    motion = {tag("p:transition"), tag("p:timing")}
    for node in list(root):
        if node.tag in motion:
            root.remove(node)
        elif node.tag == tag("mc:AlternateContent"):
            changed = False
            for branch in node:
                for item in list(branch):
                    if item.tag in motion:
                        branch.remove(item)
                        changed = True
            if changed and all(len(branch) == 0 for branch in node):
                root.remove(node)
    slide.root = root


def footer_anchors(slide, group_ref):
    group = select_shape(slide, group_ref)
    if group.tag != tag("p:grpSp"):
        raise ValueError(f"第 {slide.number} 页的页脚选择器没有指向组合。")
    lines, pages = [], []
    for node in shapes(group):
        text = "".join(t.text or "" for t in node.iter(tag("a:t"))).strip()
        bounds = box(node)
        if re.fullmatch(r"\d+(?:\s*/\s*\d+)?", text):
            pages.append(node)
        elif bounds and not text and bounds[2] >= 8 * max(1, bounds[3]):
            lines.append(node)
    inferred = {}
    if lines:
        inferred[ANCHOR_LINE] = max(lines, key=lambda item: box(item)[2])
    if len(pages) == 1:
        inferred[ANCHOR_PAGE] = pages[0]
    return inferred


def bind_anchors(slide, config):
    bindings = {}
    for shape in shapes(slide.tree):
        name = shape_name(shape)
        if name.startswith("!!"):
            if name in bindings:
                raise ValueError(f"第 {slide.number} 页锚点重名：{name}")
            bindings[name] = shape
    group = page_value(config.get("footer_group_name", {}), slide.number) if isinstance(
        config.get("footer_group_name"), dict
    ) else config.get("footer_group_name")
    if group is not None:
        bindings = footer_anchors(slide, group) | bindings
    requested = page_map(config.get("anchors", {}), slide.number)
    pill = page_value(config.get("pill_shape_id", {}), slide.number)
    card = page_value(config.get("card_bases", {}), slide.number)
    if pill is not None:
        requested[ANCHOR_PILL] = pill
    if card is not None:
        requested[ANCHOR_CARD] = card
    for name, selector in requested.items():
        if not name.startswith("!!") or len(name) <= 2:
            raise ValueError(f"第 {slide.number} 页锚点名称必须以 !! 开头：{name}")
        if selector is not None:
            shape = select_shape(slide, selector)
            if name in bindings and bindings[name] is not shape and shape_name(bindings[name]) == name:
                raise ValueError(f"第 {slide.number} 页已有锚点 {name}，请修改选择器。")
            bindings[name] = shape
    if len(set(bindings.values())) != len(bindings):
        raise ValueError(f"第 {slide.number} 页有同一个形状对应多个锚点名称。")
    for name, shape in bindings.items():
        lift_anchor(slide, shape)
        shape_meta(shape).set("name", name)
    if pill is not None:
        shape = bindings[ANCHOR_PILL]
        if shape.tag != tag("p:sp") or shape.find("p:txBody", NS) is None:
            raise ValueError(f"第 {slide.number} 页的胶囊必须是原生文字形状。")
        props = shape.find("p:spPr", NS)
        geom = props.find("a:prstGeom", NS)
        if geom is None:
            custom = props.find("a:custGeom", NS)
            if custom is not None:
                props.remove(custom)
            geom = etree.Element(tag("a:prstGeom"))
            props.insert(1 if props.find("a:xfrm", NS) is not None else 0, geom)
        for adjustment in list(geom):
            geom.remove(adjustment)
        geom.set("prst", "roundRect")
        child(geom, "a:avLst")
        shape.find("p:nvSpPr/p:cNvSpPr", NS).attrib.pop("txBox", None)
    return bindings


def set_background(slide, rid):
    content = slide.root.find("p:cSld", NS)
    previous = content.find("p:bg", NS)
    if previous is not None:
        content.remove(previous)
    bg = etree.Element(tag("p:bg"))
    props = child(bg, "p:bgPr")
    fill = child(props, "a:blipFill")
    child(fill, "a:blip").set(tag("r:embed"), rid)
    child(child(fill, "a:stretch"), "a:fillRect")
    child(props, "a:effectLst")
    content.insert(0, bg)


def apply_assets(slide, config, base, link, canvas):
    for selector, asset in page_map(config.get("images", {}), slide.number).items():
        replace_blip(select_shape(slide, selector), link((base / asset).read_bytes())[0])
    bg_spec = page_value(config.get("backgrounds", {}), slide.number)
    if isinstance(bg_spec, str):
        bg_spec = {"asset": bg_spec}
    if bg_spec:
        rid, _ = link((base / bg_spec["asset"]).read_bytes())
        if bg_spec.get("picture") is not None:
            shape = select_shape(slide, bg_spec["picture"])
            if shape.getparent() is not slide.tree:
                raise ValueError(f"第 {slide.number} 页的背景图片须位于幻灯片层。")
            replace_blip(shape, rid)
            return shape
        set_background(slide, rid)
    return next((node for node in slide.tree if node.tag == tag("p:pic")
                 and not shape_name(node).startswith("!!") and is_full_canvas(node, canvas)), None)


def ring_placement(config, page, design_size, hero, polarity_change):
    width, height = design_size
    values = config.get("override", {}).get(str(page))
    if values is None:
        default = config.get("default", [width - 130, -120, 840])
        if not finite_numbers(default, (3, 4)):
            raise ValueError("ring.default 要求 [中心 x, 中心 y, 宽度, 可选旋转角]。")
        x, y, w, angle = (*default, 0) if len(default) == 3 else default
        if hero and "default" not in config:
            x, y, w = width * .80, height * .38, width * .78
        variants = config.get("variants", [[0, 0, -12, 1], [-45, 12, -4, 1.05],
                                          [30, -8, -17, .96], [-20, 6, -8, 1.02]])
        if variants:
            variant = variants[page % len(variants)]
            if not finite_numbers(variant, (4,)):
                raise ValueError("ring.variants 要求 [横移, 纵移, 旋转角, 缩放倍率]。")
            dx, dy, r, zoom = variant
            x, y, w, angle = x + dx, y + dy, w * zoom, angle + r
        if polarity_change and not hero:
            x, w = x - 60, w * 1.12
        values = x, y, w, angle
    if not finite_numbers(values, (4,)) or values[2] <= 0:
        raise ValueError(f"第 {page} 页的光环坐标或宽度无效。")
    return values


def add_anchors(slide, anchors, canvas, scale, dark, ring_values, ring_media, background, progress, title_rule):
    cx, cy, width, degrees = ring_values
    rid, image_size = ring_media
    height = width * image_size[1] / image_size[0]
    geometry = tuple(round(v * scale) for v in (cx - width / 2, cy - height / 2, width, height))
    old_ring = anchors.get(ANCHOR_RING)
    if old_ring is not None:
        if old_ring.tag != tag("p:pic"):
            raise ValueError(f"第 {slide.number} 页的 !!光环 必须是图片。")
        pic = picture(slide, ANCHOR_RING, rid, geometry, degrees)
        previous = shape_transform(old_ring)
        previous.getparent().replace(previous, shape_transform(pic))
        replace_blip(old_ring, rid)
        pic = old_ring
    else:
        pic = picture(slide, ANCHOR_RING, rid, geometry, degrees)
    if background is None:
        slide.tree.insert(2, pic)
    else:
        background.addnext(pic)

    if title_rule is not None and ANCHOR_RULE not in anchors:
        if not finite_numbers(title_rule, (4,)) or min(title_rule[2:]) <= 0:
            raise ValueError("title_rule 要求 [x, y, 宽, 高]。")
        geometry = tuple(round(v * scale) for v in title_rule)
        pic.addnext(rectangle(slide, ANCHOR_RULE, geometry, ("0C8D80",)))
    line = anchors.get(ANCHOR_LINE)
    if line is None:
        inset = round(104 * scale)
        geometry = (inset, canvas[1] - round(76 * scale), canvas[0] - 2 * inset, max(1, round(2 * scale)))
        line = rectangle(slide, ANCHOR_LINE, geometry, ("526575" if dark else "ACBFC5",))
        slide.tree.append(line)
    bounds = box(line)
    if bounds is None or bounds[2] <= 0:
        raise ValueError(f"第 {slide.number} 页的页脚线缺少有效宽度。")
    x, y, w, h = bounds
    height = max(h, round(4 * scale))
    geometry = x, y + (h - height) // 2, max(1, round(progress * w)), height
    colors = ("0C8D80", "7C83E6")
    bar = anchors.get(ANCHOR_PROGRESS)
    if bar is None:
        bar = rectangle(slide, ANCHOR_PROGRESS, geometry, colors)
    elif bar.tag == tag("p:sp") and box(bar) is not None:
        transform = shape_transform(bar)
        transform.find("a:off", NS).attrib.update({"x": str(geometry[0]), "y": str(geometry[1])})
        transform.find("a:ext", NS).attrib.update({"cx": str(geometry[2]), "cy": str(geometry[3])})
        set_fill(bar, colors)
    else:
        raise ValueError(f"第 {slide.number} 页的 !!进度条 须为原生形状。")
    line.addnext(bar)
    return int(shape_meta(bar).attrib["id"])


def title_or_title_group(shape):
    for node in [shape, *shapes(shape)]:
        name = shape_name(node)
        if re.match(r"^(标题|副标题|title\b|subtitle\b)", name, re.I):
            return True
        if any(ph.get("type") in {"title", "ctrTitle", "subTitle"} for ph in node.iter(tag("p:ph"))):
            return True
    return False


def entrances(slide, canvas, background, excluded, click):
    ignored = (
        {shape_meta(select_shape(slide, selector)).attrib["id"] for selector in excluded} if excluded else set()
    )
    footer_y = round(6200000 * canvas[1] / 6858000)
    candidates = []
    for shape in slide.tree:
        meta = shape_meta(shape)
        bounds = box(shape)
        if (meta is None or bounds is None or meta.attrib["id"] in ignored or shape is background
                or meta.get("name", "").startswith("!!") or bounds[1] >= footer_y
                or is_full_canvas(shape, canvas) or title_or_title_group(shape)):
            continue
        candidates.append((bounds[1], bounds[0], int(meta.attrib["id"])))
    rows = []
    for candidate in sorted(candidates):
        if not rows or candidate[0] - rows[-1][0][0] >= 250000:
            rows.append([])
        rows[-1].append(candidate)
    ordered = [ident for row in rows for _, _, ident in sorted(row, key=lambda item: (item[1], item[0], item[2]))]
    step = min(110, 1100 // max(1, len(ordered) - 1))
    return [
        {"spid": ident, "order": i + 1, "trigger": "click" if click else "auto", "delay_ms": 0 if click else 150 + i * step}
        for i, ident in enumerate(ordered)
    ]


def validate_pages(config, slides):
    known = {str(slide.number) for slide in slides}
    for key in ("durations", "anchors", "pill_shape_id", "card_bases", "backgrounds", "images",
                "exclude_entrance", "title_rule", "footer_group_name", "ring.override"):
        values = config.get("ring", {}).get("override") if key == "ring.override" else config.get(key)
        if values is None or (key == "footer_group_name" and isinstance(values, str)):
            continue
        if not isinstance(values, dict) or set(values) - (known | {"default"}):
            raise ValueError(f"{key} 只接受 default 和实际存在的页码。")
    dark = config.get("dark_slides", [])
    if not isinstance(dark, list) or {str(number) for number in dark} - known:
        raise ValueError("dark_slides 含无效页码。")
    if not isinstance(config.get("click_mode", False), bool):
        raise ValueError("click_mode 须为 JSON 布尔值。")


def build_parts(parts, config, base, click):
    canvas, slides = slides_in_order(parts)
    validate_pages(config, slides)
    visible = [slide.number for slide in slides if slide.visible]
    if not visible or config.get("total_pages", len(visible)) != len(visible):
        raise ValueError("total_pages 必须等于原稿可见页数。")
    rank = {page: i for i, page in enumerate(visible, 1)}
    large = set(visible[1:2] + visible[-1:]) - {visible[0]}
    design_width = config.get("design_width", 1920)
    if not finite_numbers([design_width], (1,)) or design_width <= 0:
        raise ValueError("design_width 必须为正。")
    scale = canvas[0] / design_width
    media = Media(parts)
    ring = config.get("ring", {})
    if ring.get("asset"):
        ring_data = (base / ring["asset"]).read_bytes()
    else:
        png = BytesIO()
        make_ring().save(png, format="PNG")
        ring_data = png.getvalue()
    dark = {int(i) for i in config.get("dark_slides", [])}
    last_polarity = None
    step = 0
    for slide in slides:
        reset_motion(slide)
        relations = rels(parts, slide.part)

        def link(data):
            return media.link(slide.part, relations, data)

        background = apply_assets(slide, config, base, link, canvas)
        anchors = bind_anchors(slide, config)
        dim = slide.number in dark
        hero = slide.number in (visible[0], visible[-1])
        values = ring_placement(ring, slide.number, (design_width, canvas[1] / scale), hero,
                                slide.visible and last_polarity is not None and last_polarity != dim)
        step = rank.get(slide.number, step)
        progress = .025 if step <= 1 and len(visible) > 1 else max(.025, step / len(visible))
        bar_id = add_anchors(slide, anchors, canvas, scale, dim, values, link(ring_data), background, progress,
                             page_value(config.get("title_rule", {}), slide.number))
        excluded = config.get("exclude_entrance", {})
        selectors = excluded.get("default", []) + excluded.get(str(slide.number), [])
        entries = entrances(slide, canvas, background, selectors, click)
        duration = page_value(config.get("durations", {}), slide.number, 1200 if slide.number in large else 1000)
        if type(duration) is not int or not 0 < duration <= 4294967295:
            raise ValueError(f"第 {slide.number} 页的切换时长无效。")
        view = SimpleNamespace(_element=slide.root)
        _apply_slide_transition(view, "morph", duration, native_morph=True)
        _apply_slide_timing(view, entries, {"enter": 600, "stagger": 110}, native_morph=True,
                            fade_out_spid=bar_id if slide.number == visible[-1] else None)
        parts[slide.part] = xml_bytes(slide.root)
        parts[relationships_part(slide.part)] = xml_bytes(relations)
        if slide.visible:
            last_polarity = dim
    return media.clean()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", type=Path, help="原稿路径，也可写在配置的 input 中")
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--out", type=Path, help="成品路径，默认在原稿旁另存")
    parser.add_argument("--click-mode", action="store_true", help="每次点击出现一条正文")
    args = parser.parse_args()
    staged = None
    try:
        config = json_in(args.config)
        if not isinstance(config, dict):
            raise ValueError("Morph 配置必须为 JSON 对象。")
        base = args.config.resolve().parent
        source = args.source or (base / config["input"] if "input" in config else None)
        if source is None:
            raise ValueError("请用 --in 或配置的 input 指定原稿。")
        output = args.out or source.with_name(source.stem + "_平滑动态高级版.pptx")
        protect_output(output, source, args.config)
        parts = read_package(source)
        cleanup = build_parts(parts, config, base, args.click_mode or config.get("click_mode", False))
        output.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=output.parent, prefix=".morph-", suffix=".pptx", delete=False) as file:
            staged = Path(file.name)
        write_package(staged, parts)
        report = verify_files(source, staged)
        if not report["ok"]:
            raise ValueError(f"结构验收未通过：{json.dumps(report, ensure_ascii=False)}")
        staged.replace(output)
        emit({"output": str(output.resolve()), "cleanup": cleanup, **report})
    except (OSError, BadZipFile, KeyError, TypeError, ValueError, AttributeError, etree.XMLSyntaxError) as err:
        parser.exit(2, f"构建 Morph 演示失败：{err}\n")
    finally:
        if staged is not None:
            staged.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
