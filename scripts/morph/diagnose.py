"""只读诊断原生切换、动画、组合和位图背景。"""
from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import BadZipFile

from lxml import etree

from common import NS, emit, is_full_canvas, protect_output, read_package, shape_meta, shapes, slides_in_order, tag


def timing_delay(effect):
    condition = effect.find("p:stCondLst/p:cond", NS)
    value = condition.get("delay", "") if condition is not None else ""
    return int(value) if value.isdecimal() else None


def diagnose(parts):
    size, slides = slides_in_order(parts)
    rows = []
    for slide in slides:
        transition = slide.root.find("p:transition", NS)
        if transition is None:
            transition = slide.root.find("mc:AlternateContent/mc:Choice/p:transition", NS)
        motion_type, duration, speed = "none", None, None
        if transition is not None:
            effect = next((item for item in transition if isinstance(item.tag, str)
                           and etree.QName(item).localname not in {"sndAc", "extLst"}), None)
            motion_type = etree.QName(effect).localname if effect is not None else "default"
            raw = transition.get(tag("p14:dur"), "")
            duration = int(raw) if raw.isdecimal() else None
            speed = transition.get("spd")

        entrance = slide.root.findall(".//p:timing//p:cTn[@presetClass='entr']", NS)
        delays_by_sequence = defaultdict(list)
        for effect in entrance:
            delay = timing_delay(effect)
            if delay is not None:
                delays_by_sequence[effect.getparent().getparent()].append(delay)
        intervals = []
        for sequence in delays_by_sequence.values():
            sequence.sort()
            intervals.extend(b - a for a, b in zip(sequence, sequence[1:]))
        min_interval = min(intervals, default=None)
        presets = sorted({effect.get("presetID", "?") for effect in entrance})
        groups = []
        anchors = []
        canvas_pictures = []
        for shape in shapes(slide.tree):
            meta = shape_meta(shape)
            name = meta.get("name", "")
            group_depth = sum(parent.tag == tag("p:grpSp") for parent in shape.iterancestors())
            item = {"id": meta.attrib["id"], "name": name, "group_depth": group_depth}
            if shape.tag == tag("p:grpSp"):
                groups.append(item)
            if name.startswith("!!"):
                anchors.append(item)
            if shape.tag == tag("p:pic") and group_depth == 0 and is_full_canvas(shape, size):
                canvas_pictures.append(item)
        background = slide.root.find("p:cSld/p:bg/p:bgPr/a:blipFill", NS) is not None
        notes = []
        if duration is not None and duration < 500:
            notes.append("切换短于 500 ms")
        elif duration is None and speed == "fast":
            notes.append("仅标记 fast，XML 无法给出精确时长")
        if len(entrance) > 6 or (min_interval is not None and min_interval < 100) or len(presets) > 1:
            notes.append("入场过密或混用效果")
        if background or canvas_pictures:
            notes.append("整页位图需目视确认是否含画死的装饰")
        if any(anchor["group_depth"] for anchor in anchors):
            notes.append("组内锚点需移到幻灯片层")
        rows.append({
            "page": slide.number, "hidden": not slide.visible,
            "transition": {"type": motion_type, "duration_ms": duration, "speed": speed},
            "entrances": {"count": len(entrance), "preset_ids": presets, "min_interval_ms": min_interval},
            "groups": groups, "anchors": anchors, "background_blip": background,
            "full_canvas_pictures": canvas_pictures, "findings": notes,
        })
    kinds = Counter(row["transition"]["type"] for row in rows)
    return {
        "slide_count": len(slides), "visible_count": sum(slide.visible for slide in slides),
        "canvas_emu": size, "transition_types": dict(kinds),
        "mixed_transitions": len(kinds.keys() - {"none"}) >= 3, "slides": rows,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", type=Path, required=True)
    parser.add_argument("--out", type=Path, help="另存完整 JSON 诊断")
    args = parser.parse_args()
    try:
        protect_output(args.out, args.source)
        emit(diagnose(read_package(args.source)), args.out)
    except (OSError, BadZipFile, ValueError, KeyError, AttributeError, etree.XMLSyntaxError) as err:
        parser.exit(2, f"无法诊断 PPTX：{err}\n")


if __name__ == "__main__":
    main()
