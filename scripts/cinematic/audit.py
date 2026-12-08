"""核对保存后 PPTX 的原文、原生对象和放映配置。"""
from __future__ import annotations

from collections import Counter
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree
from PIL import Image, ImageChops
from pptx import Presentation

from common import NS, internal_target, rels, shape_meta, slides_in_order, tag
from native import GLASS_NAME, MEDIA_TYPE, VIDEO_NAME
from native_shapes import select_shape
from verify import relationship_errors, xml_parts
from video import POSTER, first_frame, inspect_video


def texts(root):
    return tuple(node.text or "" for node in root.iter(tag("a:t")))


def tables(root):
    return [([col.get("w") for col in table.findall("a:tblGrid/a:gridCol", NS)],
             [(row.get("h"), [(dict(cell.attrib), texts(cell)) for cell in row.findall("a:tc", NS)])
              for row in table.findall("a:tr", NS)])
            for table in root.iter(tag("a:tbl"))]


def series(root):
    return Counter(etree.tostring(node, method="c14n", exclusive=True)
                   for node in root.iter(tag("c:ser")))


def inspect_movie(parts, slide, ffprobe, ffmpeg, verified_media=None):
    pic = select_shape(slide, VIDEO_NAME)
    spid = shape_meta(pic).get("id")
    media = slide.root.find(".//p:video/p:cMediaNode", NS)
    trigger = slide.root.find(".//p:cond[@evt='onBegin']/p:tn[@val='2']", NS)
    cmd = slide.root.find(".//p:cmd[@type='call'][@cmd='playFrom(0.0)']", NS)
    target = f".//p:spTgt[@spid='{spid}']"
    if (media is None or media.get("mute") != "1" or media.get("showWhenStopped") != "1"
            or media.find("p:cTn[@repeatCount='indefinite'][@display='0']", NS) is None
            or trigger is None or cmd is None or cmd.find(target, NS) is None
            or media.find(target, NS) is None or slide.root.find(".//p:cTn[@presetClass='entr']", NS) is not None):
        raise ValueError(f"第 {slide.number} 页的视频播放时序不正确。")
    relationships = {rel.get("Id"): rel for rel in rels(parts, slide.part)}
    video = pic.find(".//a:videoFile", NS)
    embed = pic.find(".//p14:media", NS)
    poster = pic.find("p:blipFill/a:blip", NS)
    video_rel = relationships[video.attrib[tag("r:link")]]
    embed_rel = relationships[embed.attrib[tag("r:embed")]]
    poster_rel = relationships[poster.attrib[tag("r:embed")]]
    clip = internal_target(slide.part, video_rel, parts)
    png = internal_target(slide.part, poster_rel, parts)
    if (not clip or not png or clip != internal_target(slide.part, embed_rel, parts)
            or video_rel.get("Type") != NS["r"] + "/video" or embed_rel.get("Type") != MEDIA_TYPE
            or poster_rel.get("Type") != NS["r"] + "/image"):
        raise ValueError(f"第 {slide.number} 页的内嵌视频与首帧关系不正确。")
    media_pair = clip, png
    if verified_media is not None and media_pair in verified_media:
        return deepcopy(verified_media[media_pair])
    with TemporaryDirectory(prefix="yf-ppt-media-") as tmp:
        clip_path, frame_path = Path(tmp) / "clip.mp4", Path(tmp) / "frame.png"
        clip_path.write_bytes(parts[clip])
        video_report = inspect_video(clip_path, ffprobe)
        first_frame(clip_path, frame_path, ffmpeg)
        with Image.open(BytesIO(parts[png])) as frame, Image.open(frame_path) as decoded:
            if frame.format != "PNG" or frame.size != POSTER or ImageChops.difference(
                frame.convert("RGB"), decoded.convert("RGB")
            ).getbbox() is not None:
                raise ValueError(f"第 {slide.number} 页的 1080p Poster 与内嵌视频首帧不一致。")
    result = {**video_report, "poster_px": list(POSTER), "poster_matches_first_frame": True}
    if verified_media is not None:
        verified_media[media_pair] = deepcopy(result)
    return result


def verify_deck(source_parts, output_parts, output, plan, ffprobe, ffmpeg):
    source_xml, output_xml = map(xml_parts, (source_parts, output_parts))
    errors = relationship_errors(output_parts, output_xml)
    old_size, originals = slides_in_order(source_parts)
    new_size, slides = slides_in_order(output_parts)
    if old_size != new_size or [(s.id, s.part, s.visible) for s in originals] != [
        (s.id, s.part, s.visible) for s in slides
    ]:
        errors.append("幻灯片顺序、画布或隐藏状态变化。")
    missing = sorted(source_parts.keys() - output_parts.keys())
    if missing:
        errors.append(f"原包部件丢失 {missing}")
    all_xml = set(source_xml) | set(output_xml)
    empty = etree.Element("empty")
    mismatch = sorted(name for name in all_xml if texts(source_xml.get(name, empty))
                      != texts(output_xml.get(name, empty)))
    if mismatch:
        errors.append(f"文字顺序或内容变化 {mismatch}")
    notes = [name for name in source_parts if name.startswith("ppt/notesSlides/")]
    books = [name for name in source_parts if name.startswith("ppt/embeddings/")]
    if any(output_parts.get(name) != source_parts[name] for name in [*notes, *books]):
        errors.append("备注或嵌入工作簿发生变化。")
    if any(tables(s.root) != tables(o.root) for s, o in zip(slides, originals)):
        errors.append("表格行列、单元格或文字发生变化。")
    if any(series(source_xml[name]) != series(output_xml.get(name, empty)) for name in source_xml
           if name.startswith("ppt/charts/")):
        errors.append("原生图表的数据系列发生变化。")
    for slide in originals:
        if slide.number not in plan and output_parts.get(slide.part) != source_parts[slide.part]:
            errors.append(f"未选中的第 {slide.number} 页发生变化。")

    reopened = Presentation(output)
    pages = {}
    verified_media = {}
    for slide in slides:
        entry = plan.get(slide.number)
        if entry is None:
            continue
        behavior = slide.root.find("mc:AlternateContent/mc:Choice/p:transition", NS)
        kind = entry["transition"]
        morph = kind == "morph"
        prefix = "p159" if morph else "p14"
        native = behavior.find(f"{prefix}:{kind}", NS) if behavior is not None else None
        attrs = {"option": "byObject"} if morph else {"dir": "r", "isContent": "1", "isInverted": "0"}
        duration = "550" if morph else "750"
        if (native is None or dict(native.attrib) != attrs or behavior.get(tag("p14:dur")) != duration
                or behavior.getparent().get("Requires") != prefix
                or behavior.getparent().getparent().find(
                    "mc:Fallback/p:transition[@spd='fast']/p:fade", NS) is None):
            errors.append(f"第 {slide.number} 页的原生转场或淡化回退不正确。")
        receipt = {"chapter": entry["chapter"], "transition": kind, "transition_ms": int(duration)}
        if entry.get("glass"):
            glass = select_shape(slide, GLASS_NAME)
            rid = glass.find("p:blipFill/a:blip", NS).get(tag("r:embed"))
            refs = {rel.get("Id"): rel for rel in rels(output_parts, slide.part)}
            target = internal_target(slide.part, refs[rid], output_parts)
            with Image.open(BytesIO(output_parts[target])) as image:
                x, y, w, h = entry["hole"]
                alpha = image.getchannel("A")
                if (slide.root.find("p:cSld/p:bg/p:bgPr/a:blipFill", NS) is None
                        or alpha.crop((x, y, x + w, y + h)).getextrema()[0] != 0):
                    errors.append(f"第 {slide.number} 页的镂空或原生背景层失效。")
            receipt["hole_bbox_px"] = entry["hole"]
        timing = slide.root.find("p:timing", NS)
        if timing is not None:
            spids = {node.get("id") for node in slide.tree.iter(tag("p:cNvPr"))}
            time_ids = [node.get("id") for node in timing.iter(tag("p:cTn"))]
            if len(set(time_ids)) != len(time_ids) or any(
                node.get("spid") not in spids for node in timing.iter(tag("p:spTgt"))
            ):
                errors.append(f"第 {slide.number} 页动画目标或时序 ID 无效。")
        expected = len(entry.get("motions", []))
        groups = slide.root.findall(".//p:cTn[@presetClass='entr']", NS)
        if len(groups) != expected or any(
            group.find(f".//p:cTn[@dur='280'][@decel='100000']", NS) is None for group in groups
        ):
            errors.append(f"第 {slide.number} 页的入场组数量或缓动参数不正确。")
        receipt["entrance_groups"] = len(groups)
        if entry.get("video"):
            receipt["video"] = inspect_movie(output_parts, slide, ffprobe, ffmpeg, verified_media)
        for selector in entry.get("tables", []):
            table = select_shape(slide, selector).find(".//a:tbl", NS)
            if table.find("a:tblPr/a:tableStyleId", NS) is not None or any(
                props.find("a:lnL/a:noFill", NS) is None or props.find("a:lnR/a:noFill", NS) is None
                for props in table.iter(tag("a:tcPr"))
            ):
                errors.append(f"第 {slide.number} 页表格 {selector} 的三线表样式失效。")
        for selector, options in entry.get("charts", {}).items():
            shape = select_shape(slide, selector)
            rid = shape.find(".//c:chart", NS).get(tag("r:id"))
            chart = reopened.slides[slide.number - 1].part.related_part(rid)._element
            axes = len(list(chart.iter(tag("c:valAx"))))
            legends = len(list(chart.iter(tag("c:legend"))))
            if ("secondary" in options and axes != 2) or (options.get("hide_legend") and legends != 0):
                errors.append(f"第 {slide.number} 页图表 {selector} 重新打开后的数值轴或图例不正确。")
            receipt.setdefault("charts", {})[selector] = {"value_axes": axes, "legends": legends}
        pages[str(slide.number)] = receipt
    return {"ok": not errors, "errors": errors, "slides": len(slides), "pages": pages,
            "hidden_pages": [s.number for s in slides if not s.visible],
            "note_parts": sum(name.endswith(".xml") for name in notes), "workbooks": len(books),
            "text_mismatch_parts": mismatch}
