"""验收常规 PPTX 首稿的原生内容与跨页联动。"""
from __future__ import annotations

import argparse
from hashlib import sha256
import json
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
MEDIA_TYPES = {"audio", "video", "media"}
MEDIA_NODES = MEDIA_TYPES | {"audioFile", "videoFile", "snd"}


def hidden(shape):
    return bool(shape._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"))


def editable_items(shapes):
    for shape in shapes:
        if hidden(shape):
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from editable_items(shape.shapes)
        elif shape.has_chart or shape.has_table or (shape.has_text_frame and shape.text.strip()):
            yield shape


def moves(old, new, width, height):
    if old.shape_type != new.shape_type or old.has_chart or new.has_chart:
        return False

    def visible(shape):
        return (not hidden(shape) and shape.left < width and shape.top < height and shape.left + shape.width > 0
                and shape.top + shape.height > 0 and shape.width > 0 and shape.height > 0)

    if not (visible(old) or visible(new)):
        return False
    xshift = max(abs(old.left - new.left), abs(old.width - new.width)) * 1920 / width
    yshift = max(abs(old.top - new.top), abs(old.height - new.height)) * 1080 / height
    turn = abs((old.rotation - new.rotation + 180) % 360 - 180)
    crop = max(abs(getattr(old, name, 0) - getattr(new, name, 0))
               for name in ("crop_left", "crop_right", "crop_top", "crop_bottom"))
    return max(xshift, yshift) >= 3 or turn >= .5 or crop >= .003


def audit(path: Path):
    deck = Presentation(path)
    errors, pages = [], []
    previous = None
    media = []
    with ZipFile(path) as package:
        for name in package.namelist():
            if name.startswith("ppt/slides/_rels/") and name.endswith(".rels"):
                relationships = ElementTree.fromstring(package.read(name))
                media.extend(rel.get("Target", "未知目标") for rel in relationships
                             if rel.get("Type", "").rsplit("/", 1)[-1] in MEDIA_TYPES)

    if media:
        errors.append("普通首稿中的媒体播放关系须清理：" + "、".join(dict.fromkeys(media)))

    for page, slide in enumerate(deck.slides, 1):
        if slide._element.get("show") in ("0", "false"):
            continue
        if any(node.tag.rsplit("}", 1)[-1] in MEDIA_NODES
               for node in slide._element.iter() if isinstance(node.tag, str)):
            errors.append(f"第 {page} 页存在音视频播放对象。")
        native = list(editable_items(slide.shapes))
        current = {}
        for shape in slide.shapes:
            if not shape.name.startswith("!!"):
                continue
            if shape.name in current:
                errors.append(f"第 {page} 页的锚点名称重复：{shape.name}。")
            current[shape.name] = shape
        transitions = []
        if not native:
            errors.append(f"第 {page} 页缺少可编辑文字、表格或图表。")
        if previous is not None:
            prior_page, prior = previous
            morphs = slide._element.findall("mc:AlternateContent/mc:Choice/p:transition/p159:morph", NS)
            if not any(morph.get("option", "byObject") == "byObject" for morph in morphs):
                errors.append(f"第 {prior_page}→{page} 页缺少原生对象平滑转换。")
            transitions = sorted(name for name in current.keys() & prior.keys()
                                 if moves(prior[name], current[name], deck.slide_width, deck.slide_height))
            if not transitions:
                errors.append(f"第 {prior_page}→{page} 页缺少同名、同类型且发生位移、缩放、旋转或裁剪的可见对象。")
        pages.append({"page": page, "editable_items": len(native),
                      "native_charts": sum(item.has_chart for item in native), "moved_anchors": transitions})
        previous = (page, current)
    if not pages:
        errors.append("没有可放映的幻灯片。")
    return {"ok": not errors, "sha256": sha256(path.read_bytes()).hexdigest(),
            "visible_slides": len(pages), "media_relations": len(media), "pages": pages, "errors": errors}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    args = parser.parse_args()
    result = audit(args.pptx)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["ok"] else 2)


if __name__ == "__main__":
    main()
