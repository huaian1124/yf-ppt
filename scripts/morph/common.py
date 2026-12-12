"""读写原生演示包和定位幻灯片对象。"""
from __future__ import annotations

from dataclasses import dataclass
import json
import os
import posixpath
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile
from urllib.parse import unquote, urlsplit
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
}
ENGINE = Path(__file__).resolve().parents[2] / "engine" / "scripts"
CONTENT_TYPES = "[Content_Types].xml"
PRESENTATION = "ppt/presentation.xml"


def tag(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def child(parent, name, **attrs):
    return etree.SubElement(parent, tag(name), {key: str(value) for key, value in attrs.items()})


def parse(data):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))


def xml_bytes(root):
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def json_in(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def emit(report, path=None):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if path:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False))


def protect_output(path, *inputs):
    if path and any(path.resolve() == item.resolve() or (
        path.exists() and item.exists() and path.samefile(item)
    ) for item in inputs if item):
        raise ValueError(f"输出必须与输入文件分开：{path}")


def read_package(path):
    with ZipFile(path) as archive:
        names = [item.filename for item in archive.infolist() if not item.is_dir()]
        if len(set(names)) != len(names):
            raise ValueError("PPTX 包内有重名部件。")
        return {name: archive.read(name) for name in names}


def write_package(path, parts):
    dest = Path(path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    staged = None
    try:
        with NamedTemporaryFile(dir=dest.parent, prefix=".yf-pkg-", suffix=".tmp", delete=False) as tmp:
            staged = Path(tmp.name)
        with ZipFile(staged, "w", ZIP_DEFLATED) as archive:
            archive.writestr(CONTENT_TYPES, parts[CONTENT_TYPES])
            for name, data in parts.items():
                if name != CONTENT_TYPES:
                    archive.writestr(name, data)
        os.replace(staged, dest)
        staged = None
    finally:
        if staged is not None:
            staged.unlink(missing_ok=True)


def relationships_part(owner):
    folder, name = posixpath.split(owner)
    return posixpath.join(folder, "_rels", name + ".rels")


def relationship_owner(name):
    folder, basename = posixpath.split(name)
    return posixpath.join(posixpath.dirname(folder), basename.removesuffix(".rels"))


def internal_target(owner, rel, parts):
    if rel.get("TargetMode") == "External":
        return None
    target = urlsplit(rel.attrib["Target"])
    if target.netloc or target.scheme or "\\" in target.path:
        raise ValueError(f"{owner} 的内部关系含无效路径：{target.path}")
    for path in (target.path, unquote(target.path)):
        name = posixpath.normpath(path.lstrip("/") if path.startswith("/") else (
            posixpath.join(posixpath.dirname(owner), path) if path else owner
        ))
        if name in parts and not name.startswith("../"):
            return name
    raise ValueError(f"{owner} 中的 {rel.get('Id')} 找不到目标：{rel.get('Target')}")


def rels(parts, owner):
    data = parts.get(relationships_part(owner))
    return parse(data) if data is not None else etree.Element(tag("rel:Relationships"), nsmap={None: NS["rel"]})


def referenced_ids(root):
    prefixes = ("{" + NS["r"] + "}", "{http://purl.oclc.org/ooxml/officeDocument/relationships}")
    return {value for node in root.iter() for key, value in node.attrib.items()
            if (key.startswith(prefixes) or key == "{urn:schemas-microsoft-com:office:office}relid")
            and not (value == "" and node.tag == tag("a:hlinkClick") and node.get("action"))}


@dataclass
class Slide:
    number: int
    id: str
    part: str
    root: etree._Element

    @property
    def visible(self):
        return self.root.get("show", "1").lower() not in {"0", "false"}

    @property
    def tree(self):
        return self.root.find("p:cSld/p:spTree", NS)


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


def slides_in_order(parts):
    root = parse(parts[PRESENTATION])
    size = root.find("p:sldSz", NS)
    dims = (int(size.attrib["cx"]), int(size.attrib["cy"]))
    if min(dims) <= 0:
        raise ValueError("幻灯片画布尺寸无效。")
    slide_rels = {rel.attrib["Id"]: rel for rel in rels(parts, PRESENTATION)}
    slides = []
    entries = root.findall("p:sldIdLst/p:sldId", NS)
    for number, entry in enumerate(entries, 1):
        rel = slide_rels[entry.attrib[tag("r:id")]]
        part = internal_target(PRESENTATION, rel, parts)
        if part is None or not rel.attrib["Type"].endswith("/slide"):
            raise ValueError(f"第 {number} 页缺少有效的内部幻灯片部件。")
        slide = Slide(number, entry.attrib["id"], part, parse(parts[part]))
        if slide.tree is None:
            raise ValueError(f"第 {number} 页缺少形状树。")
        slides.append(slide)
    if not slides or len({slide.part for slide in slides}) != len(slides):
        raise ValueError("幻灯片清单为空或重复引用同一部件。")
    return dims, slides


def shape_meta(shape):
    return shape.find("./*/p:cNvPr", NS)


def shapes(tree):
    return [node.getparent().getparent() for node in tree.iter(tag("p:cNvPr"))
            if node.getparent().getparent() is not tree]


def shape_name(shape):
    return shape_meta(shape).get("name", "")


def shape_transform(shape):
    return shape.find("./*/a:xfrm", NS) if shape.tag != tag("p:graphicFrame") else shape.find("p:xfrm", NS)


def box(shape):
    transform = shape_transform(shape)
    if transform is not None:
        off, ext = transform.find("a:off", NS), transform.find("a:ext", NS)
        if off is not None and ext is not None:
            return tuple(int(node.get(attr, "0")) for node, attr in (
                (off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")
            ))
    return None


def is_full_canvas(shape, size):
    bounds = box(shape)
    return bounds is not None and (
        abs(bounds[0]) <= size[0] * .05 and abs(bounds[1]) <= size[1] * .05
        and bounds[2] >= size[0] * .95 and bounds[3] >= size[1] * .95
    )
