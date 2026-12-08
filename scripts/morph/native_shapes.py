"""保留定位和原生对象身份的锚点操作。"""
from __future__ import annotations

from hashlib import sha256
from html import escape
from io import BytesIO
import math
from numbers import Real
import posixpath
import re

import numpy as np
from lxml import etree
from PIL import Image
from pptx.oxml.shapes.autoshape import CT_Shape
from pptx.oxml.shapes.picture import CT_Picture

from common import (
    CONTENT_TYPES, NS, box, child, internal_target, parse, referenced_ids, relationship_owner, rels,
    shape_meta, shape_name, shape_transform, shapes, tag, xml_bytes,
)

ANCHOR_RING = "!!光环"
ANCHOR_PILL = "!!胶囊"
ANCHOR_RULE = "!!标题短线"
ANCHOR_LINE = "!!页脚线"
ANCHOR_PAGE = "!!页码"
ANCHOR_PROGRESS = "!!进度条"
ANCHOR_CARD = "!!深色主卡"


def finite_numbers(values, lengths):
    return (isinstance(values, (list, tuple)) and len(values) in lengths
            and all(isinstance(value, Real) and not isinstance(value, bool) and math.isfinite(value) for value in values))


def select_shape(slide, selector):
    key = str(selector)
    matches = [shape for shape in shapes(slide.tree) if (
        shape_meta(shape).get("id") == key if key.isdecimal() else shape_name(shape) == key
    )]
    if len(matches) != 1:
        raise ValueError(f"第 {slide.number} 页匹配不到唯一对象：{selector!r}")
    return matches[0]


def xy_of(transform, name, a, b):
    node = transform.find(f"a:{name}", NS)
    return np.array([int(node.attrib[a]), int(node.attrib[b])], dtype=float)


def orientation(transform):
    angle = math.radians(int(transform.get("rot", "0")) / 60000)
    cos, sin = math.cos(angle), math.sin(angle)
    signs = [-1 if transform.get(f"flip{axis}") in {"1", "true"} else 1 for axis in ("H", "V")]
    return np.array([[cos, -sin], [sin, cos]]) @ np.diag(signs)


def lift_anchor(slide, shape):
    parent = shape.getparent()
    if shape.tag == tag("p:grpSp"):
        raise ValueError(f"第 {slide.number} 页须选择组内的单独对象来作为锚点：{shape_name(shape)}")
    if parent is slide.tree:
        return
    transform = shape_transform(shape)
    if transform is None or box(shape) is None:
        raise ValueError(f"第 {slide.number} 页的组内锚点缺少绝对变换：{shape_name(shape)}")
    dimensions = xy_of(transform, "ext", "cx", "cy")
    center = xy_of(transform, "off", "x", "y") + dimensions / 2
    basis = orientation(transform)
    top_group = parent
    while parent is not slide.tree:
        group = parent.find("p:grpSpPr/a:xfrm", NS)
        if parent.tag != tag("p:grpSp") or group is None:
            raise ValueError(f"第 {slide.number} 页的组内锚点无法定位：{shape_name(shape)}")
        outer_extent = xy_of(group, "ext", "cx", "cy")
        child_extent = xy_of(group, "chExt", "cx", "cy")
        if min(child_extent) <= 0 or min(outer_extent) <= 0:
            raise ValueError(f"第 {slide.number} 页锚点的组合坐标系退化。")
        move = orientation(group) @ np.diag(outer_extent / child_extent)
        center = xy_of(group, "off", "x", "y") + outer_extent / 2 + move @ (
            center - xy_of(group, "chOff", "x", "y") - child_extent / 2
        )
        basis = move @ basis
        top_group = parent
        parent = parent.getparent()

    scales = np.linalg.norm(basis, axis=0)
    if abs(basis[:, 0] @ basis[:, 1]) > 1e-7 * scales.prod():
        raise ValueError(f"第 {slide.number} 页锚点存在剪切变形，请先在 PowerPoint 中整理组合。")
    extent = np.rint(dimensions * scales).astype("int64")
    off = np.rint(center - extent / 2).astype("int64")
    angle_emu = round(math.degrees(math.atan2(basis[1, 0], basis[0, 0])) % 360 * 60000)
    transform.set("rot", str(angle_emu))
    transform.attrib.pop("flipH", None)
    transform.set("flipV", "1" if np.linalg.det(basis) < 0 else "0")
    transform.find("a:off", NS).attrib.update({"x": str(off[0]), "y": str(off[1])})
    transform.find("a:ext", NS).attrib.update({"cx": str(extent[0]), "cy": str(extent[1])})
    top_group.addprevious(shape)


def next_shape_id(slide):
    return 1 + max((int(meta.get("id", "0")) for meta in slide.tree.iter(tag("p:cNvPr"))), default=0)


def picture(slide, name, rid, geometry, degrees=0):
    pic = CT_Picture.new_pic(next_shape_id(slide), escape(name, quote=True), "", rid, *geometry)
    shape_transform(pic).set("rot", str(round((degrees % 360) * 60000)))
    return pic


def set_fill(shape, colors):
    props = shape.find("p:spPr", NS)
    for fill in list(props):
        if fill.tag in {tag("a:" + name) for name in ("noFill", "solidFill", "gradFill",
                                                    "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag")}:
            props.remove(fill)
    before = next((node for node in props if node.tag in {tag("a:scene3d"), tag("a:sp3d"), tag("a:extLst")}), None)
    holder = etree.Element(tag("a:spPr"))
    if len(colors) == 1:
        child(child(holder, "a:solidFill"), "a:srgbClr", val=colors[0])
    else:
        gradient = child(holder, "a:gradFill", rotWithShape="1")
        stops = child(gradient, "a:gsLst")
        for i, color in enumerate(colors):
            child(child(stops, "a:gs", pos=i * 100000), "a:srgbClr", val=color)
        child(gradient, "a:lin", ang=0, scaled="0")
    child(child(holder, "a:ln"), "a:noFill")
    child(holder, "a:effectLst")
    for node in list(holder):
        if before is None:
            props.append(node)
        else:
            before.addprevious(node)


def rectangle(slide, name, geometry, colors):
    node = CT_Shape.new_autoshape_sp(next_shape_id(slide), escape(name, quote=True), "rect", *geometry)
    node.remove(node.find("p:txBody", NS))
    set_fill(node, colors)
    return node


def replace_blip(shape, rid):
    image = shape.find("p:blipFill/a:blip", NS)
    if shape.tag != tag("p:pic") or image is None:
        raise ValueError(f"需要选择原生图片来替换素材：{shape_name(shape)}")
    image.attrib.pop(tag("r:link"), None)
    image.set(tag("r:embed"), rid)
    for extension in image.findall("a:extLst/a:ext", NS):
        if any(isinstance(node.tag, str) and node.tag.endswith("}svgBlip") for node in extension):
            extension.getparent().remove(extension)


class Media:
    """在多个幻灯片之间复用相同二进制内容，并维护各页关系。"""

    def __init__(self, parts):
        self.parts = parts
        self.types = parse(parts[CONTENT_TYPES])
        self.assets = {sha256(data).digest(): name for name, data in parts.items()
                       if name.startswith("ppt/media/")}

    def link(self, owner, relationships, data):
        with Image.open(BytesIO(data)) as image:
            ext = {"PNG": "png", "JPEG": "jpeg"}.get(image.format)
            size = image.size
            image.verify()
        if not ext:
            raise ValueError("替换素材须为 PNG 或 JPEG。")
        rid = self.link_asset(owner, relationships, data, ext, f"image/{ext}", NS["r"] + "/image")
        return rid, size

    def link_asset(self, owner, relationships, data, ext, mime, rel_type):
        digest = sha256(data).digest()
        name = self.assets.get(digest)
        if name is None:
            name = f"ppt/media/yf-morph-{digest.hex()}.{ext}"
            self.parts[name] = data
            self.assets[digest] = name
            if not any(node.get("Extension", "").lower() == ext for node in self.types):
                self.types.insert(0, etree.Element(tag("ct:Default"), Extension=ext, ContentType=mime))
        for rel in relationships:
            if rel.get("Type") == rel_type:
                try:
                    target = internal_target(owner, rel, self.parts)
                except ValueError:
                    continue
                if target == name:
                    return rel.attrib["Id"]
        current = [int(rel.attrib["Id"][3:]) for rel in relationships
                   if re.fullmatch(r"rId[0-9]+", rel.get("Id", ""))]
        rid = f"rId{max(current, default=0) + 1}"
        child(relationships, "rel:Relationship",
              Id=rid, Type=rel_type, Target=posixpath.relpath(name, posixpath.dirname(owner)))
        return rid

    def clean(self):
        used_media = set()
        removed_rels = 0
        for name in [name for name in self.parts if name.endswith(".rels")]:
            linked = parse(self.parts[name])
            owner = relationship_owner(name)
            editable_xml = owner and owner in self.parts and owner.endswith((".xml", ".vml"))
            refs = referenced_ids(parse(self.parts[owner])) if editable_xml else None
            changed = False
            for rel in list(linked):
                if refs is not None and rel.get("Type", "").endswith("/image") and rel.get("Id") not in refs:
                    linked.remove(rel)
                    removed_rels += 1
                    changed = True
                    continue
                target = internal_target(owner, rel, self.parts)
                if target and target.startswith("ppt/media/"):
                    used_media.add(target)
            if changed:
                self.parts[name] = xml_bytes(linked)
        stale = {n for n in self.parts if n.startswith("ppt/media/")} - used_media
        for name in stale:
            del self.parts[name]
        for override in list(self.types):
            if override.get("PartName", "").lstrip("/") in stale:
                self.types.remove(override)
        self.parts[CONTENT_TYPES] = xml_bytes(self.types)
        return {"relationships": removed_rels, "media_parts": len(stale)}
