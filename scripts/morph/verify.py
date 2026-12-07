"""核对原稿文字、页面、关系、锚点及原生 Morph 时间线。"""
from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.exc import PackageNotFoundError

from common import (
    CONTENT_TYPES, ENGINE, NS, emit, internal_target, parse, protect_output, read_package, referenced_ids,
    relationship_owner, relationships_part, shape_meta, shapes, slides_in_order, tag,
)
from diagnose import timing_delay

sys.path.append(str(ENGINE))
from html_to_pptx import audit_pptx_timing_xml


def xml_parts(parts):
    return {name: parse(data) for name, data in parts.items() if name.endswith((".xml", ".rels", ".vml"))}


def text_counters(xml):
    counters = {name: Counter(node.text or "" for node in root.iter(tag("a:t"))) for name, root in xml.items()}
    return {name: counter for name, counter in counters.items() if counter}


def relationship_errors(parts, xml):
    errors = []
    for name, root in xml.items():
        if name.endswith(".rels"):
            owner = relationship_owner(name)
            if owner and owner not in parts:
                errors.append(f"关系部件缺少源文件：{name}")
            ids = [rel.get("Id") for rel in root]
            if None in ids or len(set(ids)) != len(ids):
                errors.append(f"关系 ID 缺失或重名：{name}")
            for rel in root:
                try:
                    internal_target(owner, rel, parts)
                except (ValueError, KeyError) as err:
                    errors.append(str(err))
        else:
            linked = xml.get(relationships_part(name))
            ids = {rel.get("Id") for rel in linked} if linked is not None else set()
            missing = referenced_ids(root) - ids
            if missing:
                errors.append(f"{name} 引用了缺失的关系：{sorted(missing)}")
    return errors


def transition_check(slide, errors):
    transitions = slide.root.findall("mc:AlternateContent/mc:Choice/p:transition", NS)
    morph = [node for node in transitions if node.find("p159:morph", NS) is not None]
    if len(morph) != 1 or morph[0].find("p159:morph", NS).get("option") != "byObject":
        errors.append(f"第 {slide.number} 页缺少唯一的按对象平滑切换。")
        return None
    transition = morph[0]
    choice = transition.getparent()
    wrapper = choice.getparent()
    fallback = wrapper.find("mc:Fallback/p:transition", NS)
    if (fallback is None or fallback.find("p:fade", NS) is None or fallback.get("spd") != "slow"
            or choice.get("Requires") != "p159" or choice.nsmap.get("p159") != NS["p159"]
            or slide.root.nsmap.get("p14") != NS["p14"] or slide.root.nsmap.get("mc") != NS["mc"]):
        errors.append(f"第 {slide.number} 页的兼容回退或命名空间无效。")
    duration = transition.get(tag("p14:dur"), "")
    if not duration.isdecimal() or not 0 < int(duration) <= 4294967295 or transition.get("spd") != "slow":
        errors.append(f"第 {slide.number} 页的平滑时长或速度无效。")
    motion_nodes = [n for n in slide.root if n is wrapper or n.tag in (tag("p:timing"), tag("p:extLst"))]
    slots = [0 if n is wrapper else 1 if n.tag == tag("p:timing") else 2 for n in motion_nodes]
    if slots != sorted(set(slots)) or slide.root.find("p:transition", NS) is not None:
        errors.append(f"第 {slide.number} 页的切换、时间线和扩展节点次序或数量错误。")
    return int(duration) if duration.isdecimal() else None


def entrance_check(slide, errors):
    timing = slide.root.find("p:timing", NS)
    if timing is None:
        return {"entrances": 0, "mode": None}
    nodes = timing.findall(".//p:cTn", NS)
    ids = [node.get("id") for node in nodes]
    if None in ids or len(ids) != len(set(ids)):
        errors.append(f"第 {slide.number} 页时间线节点 ID 有重名或空值。")
    metadata = {shape_meta(node).get("id"): shape_meta(node).get("name", "") for node in shapes(slide.tree)}
    entries = [node for node in nodes if node.get("presetClass") == "entr"]
    delays, targets = [], []
    for entry in entries:
        target_ids = {item.get("spid") for item in entry.findall(".//p:spTgt", NS)}
        if len(target_ids) != 1 or any(sid not in metadata or metadata[sid].startswith("!!") for sid in target_ids):
            errors.append(f"第 {slide.number} 页入场目标丢失或误用了锚点。")
        targets.extend(target_ids)
        attributes = {}
        for anim in entry.findall(".//p:anim", NS):
            name = anim.findtext("p:cBhvr/p:attrNameLst/p:attrName", namespaces=NS)
            attributes[name] = (
                [value.get("val") for value in anim.findall(".//p:strVal", NS)],
                anim.find("p:cBhvr/p:cTn", NS),
            )
        x = attributes.get("ppt_x", (None, None))[0]
        y, behavior = attributes.get("ppt_y", (None, None))
        fade = entry.find(".//p:animEffect[@transition='in'][@filter='fade']/p:cBhvr/p:cTn", NS)
        if (entry.get("presetID") != "42" or x != ["#ppt_x", "#ppt_x"]
                or y != ["#ppt_y+0.03", "#ppt_y"] or behavior is None or behavior.get("decel") != "100000"
                or behavior.get("dur") != "600" or fade is None or fade.get("dur") != "600"):
            errors.append(f"第 {slide.number} 页淡入上浮参数不符合规范。")
        delays.append(timing_delay(entry))
    mode = None
    if entries:
        mode = "click" if entries[0].get("nodeType") == "clickEffect" else "auto"
        count = len(entries)
        step = min(110, 1100 // max(count - 1, 1))
        expected = [0] * count if mode == "click" else [150 + i * step for i in range(count)]
        expected_type = "clickEffect" if mode == "click" else "withEffect"
        if delays != expected or any(entry.get("nodeType") != expected_type for entry in entries):
            errors.append(f"第 {slide.number} 页的触发模式或入场间隔不符合规范。")
    if len(set(targets)) != len(targets) or any(node.get("animBg") != "1" for node in timing.findall(".//p:bldP", NS)):
        errors.append(f"第 {slide.number} 页有重复入场或文字构建参数错误。")
    return {"entrances": len(entries), "mode": mode}


def verify_files(original, output):
    before, after = read_package(original), read_package(output)
    before_xml, after_xml = xml_parts(before), xml_parts(after)
    before_text, after_text = text_counters(before_xml), text_counters(after_xml)
    text_diff = [name for name in sorted(before_text.keys() | after_text.keys())
                 if before_text.get(name) != after_text.get(name)]
    old_size, old = slides_in_order(before)
    new_size, new = slides_in_order(after)
    source_ids = [(slide.id, slide.part, slide.visible) for slide in old]
    output_ids = [(slide.id, slide.part, slide.visible) for slide in new]
    preserved = old_size == new_size and source_ids == output_ids
    relations = relationship_errors(after, after_xml)
    open_error = None
    try:
        open_ok = len(Presentation(original).slides) == len(old) and len(Presentation(output).slides) == len(new)
    except (OSError, KeyError, ValueError, PackageNotFoundError, etree.XMLSyntaxError) as err:
        open_ok, open_error = False, str(err)
    with ZipFile(output) as archive:
        zip_ok = archive.namelist()[0] == CONTENT_TYPES
        deflated = all(item.compress_type == ZIP_DEFLATED for item in archive.infolist() if not item.is_dir())
    errors = audit_pptx_timing_xml(output) if open_ok else []
    rows, adjacent = [], []
    last = None
    for slide in new:
        anchors = {}
        for shape in shapes(slide.tree):
            name = shape_meta(shape).get("name", "")
            if not name.startswith("!!"):
                continue
            if name in anchors or shape.getparent() is not slide.tree or shape.tag == tag("p:grpSp"):
                errors.append(f"第 {slide.number} 页锚点重名或在组内：{name}")
            anchors[name] = shape.tag
        if slide.visible and last:
            matched = sorted(name for name in anchors.keys() & last[1].keys() if anchors[name] == last[1][name])
            adjacent.append({"pages": [last[0], slide.number], "anchors": matched})
            if len(matched) < 3:
                errors.append(f"第 {last[0]}、{slide.number} 页只有 {len(matched)} 个同类同名锚点。")
        if slide.visible:
            last = slide.number, anchors
        rows.append({"page": slide.number, "duration_ms": transition_check(slide, errors),
                     **entrance_check(slide, errors), "anchor_count": len(anchors)})
    return {
        "ok": open_ok and preserved and zip_ok and deflated and not (text_diff or relations or errors),
        "open_ok": open_ok, "open_error": open_error, "page_order_and_visibility_preserved": preserved,
        "slide_count": len(new), "hidden_pages": [slide.number for slide in new if not slide.visible],
        "xml_parts_parsed": {"source": len(before_xml), "output": len(after_xml)},
        "text_mismatch_parts": text_diff, "relationship_errors": relations,
        "content_types_first": zip_ok, "zip_deflated": deflated, "adjacent_visible_pairs": adjacent, "slides": rows,
        "motion_errors": errors,
    }


def render_all(path, destination, expected):
    from verify_deck import render_pptx_to_pngs

    destination.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination, prefix=".morph-render-") as directory:
        report = render_pptx_to_pngs(path, Path(directory), include_hidden=True)
        if report["ok"] and len(report["images"]) == expected:
            report["images"] = [str(shutil.copy2(image, destination)) for image in report["images"]]
        else:
            report.update(ok=False, images=[], error=report.get("error", "渲染页数与总页数不符。"))
        return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--orig", type=Path, required=True)
    parser.add_argument("--new", type=Path, required=True)
    parser.add_argument("--out", type=Path, help="另存完整 JSON 验收")
    parser.add_argument("--render-dir", type=Path, help="用 LibreOffice 静态渲染全部页面，包括隐藏页")
    args = parser.parse_args()
    try:
        protect_output(args.out, args.orig, args.new)
        report = verify_files(args.orig, args.new)
        if args.render_dir:
            report["static_render"] = render_all(args.new, args.render_dir, report["slide_count"])
            report["ok"] = report["ok"] and report["static_render"]["ok"]
        emit(report, args.out)
    except (OSError, BadZipFile, ValueError, KeyError, AttributeError, etree.XMLSyntaxError) as err:
        parser.exit(2, f"验收 PPTX 失败：{err}\n")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
