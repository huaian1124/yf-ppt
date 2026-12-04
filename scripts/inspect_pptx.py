from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys
from zipfile import BadZipFile

from lxml.etree import XMLSyntaxError
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.exc import InvalidXmlError, PackageNotFoundError
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.parts.slide import SlideMasterPart
from pptx.shapes.picture import Picture

ENGINE = Path(__file__).resolve().parents[1] / "engine" / "scripts"
sys.path.insert(0, str(ENGINE))
from extract_pptx import _iter_shapes_recursive


def has_embedded_data(chart) -> bool:
    try:
        workbook = chart.part.chart_workbook.xlsx_part
    except (KeyError, ValueError):
        return False
    return workbook is not None and workbook.content_type == CT.SML_SHEET


def inspect_slide(slide, number: int) -> dict:
    shapes = [shape for shape in _iter_shapes_recursive(slide.shapes) if shape.shape_type != MSO_SHAPE_TYPE.GROUP]
    charts = [shape.chart for shape in shapes if shape.has_chart]
    pictures = sum(isinstance(shape, Picture) for shape in shapes)
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return {
        "slide": number,
        "editable_text_shapes": sum(shape.has_text_frame and bool(shape.text_frame.text.strip()) for shape in shapes),
        "native_tables": sum(shape.has_table for shape in shapes),
        "native_charts": len(charts),
        "charts_with_embedded_data": sum(has_embedded_data(chart) for chart in charts),
        "pictures": pictures,
        "has_speaker_notes": bool(notes and notes.text.strip()),
        "picture_only": bool(pictures) and pictures == len(shapes),
    }


def slide_parts(slide, cache: dict) -> dict[str, str]:
    pending = [slide.part]
    parts = {}
    while pending:
        part = pending.pop()
        name = str(part.partname)
        if name in parts:
            continue
        if part not in cache:
            relationships = sorted(part.rels.values(), key=lambda rel: rel.rId)
            targets = [(rel.rId, rel.reltype, rel.is_external, rel.target_ref) for rel in relationships]
            digest = hashlib.sha256(part.blob)
            digest.update(json.dumps(targets).encode("utf-8"))
            # 页间链接和母版的版式清单只记录关系，避免把无关页面算成已改动。
            dependencies = [
                rel.target_part for rel in relationships
                if not rel.is_external and rel.reltype != RT.SLIDE
                and not (isinstance(part, SlideMasterPart) and rel.reltype == RT.SLIDE_LAYOUT)
            ]
            cache[part] = digest.hexdigest(), dependencies
        parts[name], dependencies = cache[part]
        pending.extend(dependencies)
    return parts


def compare_decks(current, baseline, baseline_path: Path) -> dict:
    before_cache, after_cache = {}, {}
    changed = []
    for number, (old_slide, new_slide) in enumerate(zip(baseline.slides, current.slides), 1):
        before = slide_parts(old_slide, before_cache)
        after = slide_parts(new_slide, after_cache)
        parts = sorted(name for name in before.keys() | after.keys() if before.get(name) != after.get(name))
        if parts:
            changed.append({"slide": number, "parts": parts})

    old_ids = [slide.slide_id for slide in baseline.slides]
    new_ids = [slide.slide_id for slide in current.slides]
    common_ids = set(old_ids).intersection(new_ids)
    return {
        "baseline": str(baseline_path),
        "baseline_slide_count": len(baseline.slides),
        "canvas_changed": (baseline.slide_width, baseline.slide_height) != (current.slide_width, current.slide_height),
        "changed_slides": changed,
        "added_slides": [number for number, slide_id in enumerate(new_ids, 1) if slide_id not in common_ids],
        "removed_slides": [number for number, slide_id in enumerate(old_ids, 1) if slide_id not in common_ids],
        "slide_order_changed": ([slide_id for slide_id in old_ids if slide_id in common_ids]
                                != [slide_id for slide_id in new_ids if slide_id in common_ids]),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="只读检查 PPTX 的可编辑对象，并可与原稿逐页比对。")
    parser.add_argument("pptx", type=Path, help="待检查的 PPTX 文件")
    parser.add_argument("--baseline", type=Path, help="按相同页序比对的旧稿或模板")
    parser.add_argument("--allow-pages", type=int, nargs="+", help="仅允许指定原稿页码发生变化，例如 2 4 7")
    args = parser.parse_args()
    if args.allow_pages is not None and args.baseline is None:
        parser.error("--allow-pages 需要同时提供 --baseline 原稿。")
    exit_code = 0
    try:
        deck = Presentation(args.pptx)
        report = {
            "pptx": str(args.pptx),
            "canvas_emu": [deck.slide_width, deck.slide_height],
            "slide_count": len(deck.slides),
            "slides": [inspect_slide(slide, index) for index, slide in enumerate(deck.slides, 1)],
        }
        if args.baseline is not None:
            comparison = compare_decks(deck, Presentation(args.baseline), args.baseline)
            report["comparison"] = comparison
            if args.allow_pages is not None:
                allowed = set(args.allow_pages)
                if any(not 1 <= page <= comparison["baseline_slide_count"] for page in allowed):
                    parser.error("--allow-pages 必须是原稿中存在的正整数页码。")
                unexpected = [change["slide"] for change in comparison["changed_slides"]
                              if change["slide"] not in allowed]
                structure_changed = any(comparison[key] for key in (
                    "canvas_changed", "added_slides", "removed_slides", "slide_order_changed",
                ))
                passed = not unexpected and not structure_changed
                report["scope_check"] = {
                    "allowed_slides": sorted(allowed), "unexpected_slides": unexpected, "passed": passed,
                }
                exit_code = 0 if passed else 1
    except (BadZipFile, InvalidXmlError, KeyError, OSError, PackageNotFoundError, ValueError, XMLSyntaxError) as exc:
        parser.exit(2, f"yf-PPT：无法读取 PPTX 结构。{exc}\n")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
