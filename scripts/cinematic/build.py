"""给既有宽屏 PPTX 加上电影级原生放映效果，并核对原始内容。"""
from __future__ import annotations

import argparse
from collections import Counter
from io import BytesIO
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from lxml import etree
from pptx import Presentation
from pptx.exc import PackageNotFoundError

sys.path.append(str(Path(__file__).resolve().parents[1] / "morph"))
from common import (
    CONTENT_TYPES, NS, box, emit, internal_target, is_full_canvas, json_in, protect_output, read_package,
    relationships_part, rels, reset_motion, set_background, shape_name, shapes, slides_in_order, tag,
    write_package, xml_bytes,
)
from native_shapes import Media, picture, select_shape
from assets import glass_card
from audit import verify_deck
from native import (
    GLASS_NAME, MEDIA_TYPE, anchors, avoid_hole, divider, entrances, geometry, hardware, movie, opaque_panel,
    set_text_style, transition,
)
from native_data import modify_chart, three_rule_table
from video import binary
from verify_deck import render_pptx_to_pngs


FIELDS = {"chapter", "background", "replace_background", "glass", "video", "poster", "opaque_panel",
          "kicker", "fonts", "cutout", "avoid", "dividers", "motions", "tables", "charts"}


def read_plan(config, slides):
    pages = json_in(config)["slides"]
    if not isinstance(pages, dict) or not pages or pages.keys() - {str(slide.number) for slide in slides}:
        raise ValueError("slides 须由有效页码组成。")
    plan = {}
    for key, entry in pages.items():
        if not isinstance(entry, dict) or entry.keys() - FIELDS:
            raise ValueError(f"第 {key} 页有未知配置项。")
        if not isinstance(entry.get("chapter"), str) or not entry["chapter"].strip():
            raise ValueError(f"第 {key} 页须指定章节。")
        if entry.get("video"):
            if not all(entry.get(name) for name in ("poster", "opaque_panel", "kicker")):
                raise ValueError(f"第 {key} 页视频需要 poster、opaque_panel 和 kicker。")
            if any(entry.get(name) for name in ("glass", "motions", "background")):
                raise ValueError(f"第 {key} 页视频须使用不透明容器，前景保持静态。")
        else:
            if entry.get("poster") or entry.get("opaque_panel"):
                raise ValueError(f"第 {key} 页的 poster 和 opaque_panel 须与视频同时使用。")
            if entry.get("glass") and not entry.get("background"):
                raise ValueError(f"第 {key} 页镂空卡需要独立背景。")
        plan[int(key)] = entry
    return plan


def linked_chart_counts(parts, slides):
    return Counter(internal_target(slide.part, rel, parts) for slide in slides for rel in rels(parts, slide.part)
                   if rel.get("Type", "").endswith("/chart"))


def add_layers(slide, entry, canvas, base, media, relationships):
    def image(data):
        return media.link(slide.part, relationships, data)

    if slide.root.find(".//a:videoFile", NS) is not None or slide.root.find(".//p14:media", NS) is not None:
        raise ValueError(f"第 {slide.number} 页已有多媒体，请保留原页或先在副本里移除原视频。")
    if entry.get("replace_background") is not None:
        old = select_shape(slide, entry["replace_background"])
        if (old.getparent() is not slide.tree or old.tag != tag("p:pic") or not is_full_canvas(old, canvas)
                or not (entry.get("background") or entry.get("video"))):
            raise ValueError(f"第 {slide.number} 页只可替换明确选中的全幅背景图片。")
        slide.tree.remove(old)
    if entry.get("background") or entry.get("video"):
        if any(node.tag == tag("p:pic") and is_full_canvas(node, canvas) for node in slide.tree):
            raise ValueError(f"第 {slide.number} 页仍有全幅图片遮住背景层，请通过 replace_background 指定它。")
    if entry.get("background"):
        set_background(slide, image((base / entry["background"]).read_bytes())[0])
    if entry.get("glass"):
        glass = entry["glass"]
        bounds = glass["box"]
        emu = geometry(bounds, canvas)
        card, hole = glass_card(round(bounds[2]), round(bounds[3]), glass["number"],
                                base / glass["font"] if glass.get("font") else None)
        x, y, w, h = hole
        avoid_hole(slide, (bounds[0] + x, bounds[1] + y, w, h), canvas,
                   [*entry.get("avoid", []), *([entry["kicker"]] if entry.get("kicker") else [])])
        entry["hole"] = hole
        stream = BytesIO()
        card.save(stream, format="PNG")
        slide.tree.insert(2, picture(slide, GLASS_NAME, image(stream.getvalue())[0], emu))
    for spec in entry.get("dividers", []):
        divider(slide, spec, canvas)
    if entry.get("video"):
        opaque_panel(slide, entry["opaque_panel"])
        for node in shapes(slide.tree):
            bounds = box(node)
            if bounds and bounds[2] * bounds[3] >= canvas[0] * canvas[1] / 4 and node.xpath(
                "./p:spPr/*[self::a:solidFill or self::a:gradFill]//a:alpha[number(@val) < 100000]",
                namespaces=NS
            ):
                raise ValueError(f"第 {slide.number} 页视频前景存在大面积半透明填充 {shape_name(node)}。")
        data = (base / entry["video"]).read_bytes()
        movie_id = media.link_asset(slide.part, relationships, data, "mp4", "video/mp4", NS["r"] + "/video")
        media_id = media.link_asset(slide.part, relationships, data, "mp4", "video/mp4", MEDIA_TYPE)
        poster_id = image((base / entry["poster"]).read_bytes())[0]
        movie(slide, canvas, movie_id, media_id, poster_id)
    if entry.get("cutout"):
        spec = entry["cutout"]
        hardware(slide, spec, canvas, (base / spec["asset"]).read_bytes(), image)


def build(source, config, temp, original, canvas, slides, plan):
    base = config.parent
    parts = original.copy()
    media = Media(parts)
    chart_counts = linked_chart_counts(parts, slides)
    original_deck = Presentation(source) if any(entry.get("charts") for entry in plan.values()) else None
    prev_visible = None
    for slide in slides:
        entry = plan.get(slide.number)
        if entry is None:
            if slide.visible:
                prev_visible = None
            continue
        try:
            relationships = rels(parts, slide.part)
            reset_motion(slide)
            add_layers(slide, entry, canvas, base, media, relationships)
            current_anchors = anchors(slide)
            same_chapter = prev_visible is not None and prev_visible[0] == entry["chapter"]
            if same_chapter and not any(prev_visible[1].get(name) == kind for name, kind in current_anchors.items()):
                raise ValueError("同章相邻页需要至少一组同类型、同名的 !! 锚点。")
            transition(slide, same_chapter)
            entry["transition"] = "morph" if same_chapter else "prism"
            fixed = {select_shape(slide, selector) for selector in entry.get("avoid", [])}
            for selector, face in entry.get("fonts", {}).items():
                set_text_style(select_shape(slide, selector), face)
            if entry.get("kicker") is not None:
                kicker = select_shape(slide, entry["kicker"])
                if not any(item.text for item in kicker.iter(tag("a:t"))):
                    raise ValueError("kicker 须选择带文字的原生标题。")
                set_text_style(kicker, "Bahnschrift", spacing=160)
                fixed.add(kicker)
            if entry.get("motions"):
                if not isinstance(entry["motions"], list):
                    raise ValueError("motions 须为对象名称或 ID 列表。")
                entrances(slide, entry["motions"], fixed)
            for selector in entry.get("tables", []):
                three_rule_table(select_shape(slide, selector))
            for selector, options in entry.get("charts", {}).items():
                chart = select_shape(slide, selector).find(".//c:chart", NS)
                if chart is None or not isinstance(options, dict) or options.keys() - {"secondary", "hide_legend"}:
                    raise ValueError("charts 须选择原生图表，并指定 secondary 或 hide_legend。")
                rid = chart.get(tag("r:id"))
                chart_part = original_deck.slides[slide.number - 1].part.related_part(rid)
                name = str(chart_part.partname).lstrip("/")
                if chart_counts[name] != 1:
                    raise ValueError("多个页面复用同一图表部件，须先在原稿中将它复制为独立图表。")
                modify_chart(chart_part, options)
                parts[name] = chart_part.blob
            parts[slide.part] = xml_bytes(slide.root)
            parts[relationships_part(slide.part)] = xml_bytes(relationships)
            if slide.visible:
                prev_visible = entry["chapter"], current_anchors
        except (AttributeError, KeyError, TypeError, ValueError) as exc:
            raise ValueError(f"第 {slide.number} 页配置失败，{exc}") from exc
    parts[CONTENT_TYPES] = xml_bytes(media.types)
    write_package(temp, parts)


def schema_check(pptx, dll):
    shell = shutil.which("powershell.exe")
    if not shell or not dll.is_file():
        raise ValueError("Schema 核验需要 Windows PowerShell 和 Open XML SDK 2.20.0 的 net46 DLL。")
    run = subprocess.run(
        [shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(Path(__file__).with_name("schema.ps1")),
         "-Pptx", str(pptx), "-SdkDll", str(dll.resolve())],
        capture_output=True, timeout=90, encoding="utf-8", errors="replace",
    )
    if run.returncode:
        raise ValueError(f"Open XML Schema 检查失败\n{run.stdout.strip()}\n{run.stderr.strip()}")
    return "Open XML SDK 2.20.0 / Office 2021"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", type=Path, required=True)
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--ffmpeg")
    parser.add_argument("--ffprobe")
    parser.add_argument("--report", type=Path)
    parser.add_argument("--render-dir", type=Path)
    parser.add_argument("--schema-dll", type=Path)
    args = parser.parse_args()
    try:
        source, config, output = (path.resolve() for path in (args.source, args.config, args.out))
        original = read_package(source)
        canvas, slides = slides_in_order(original)
        if abs(canvas[0] / canvas[1] - 16 / 9) > .003:
            raise ValueError("电影级改版按 16:9 宽屏坐标工作。")
        plan = read_plan(config, slides)
        inputs = [source, config, args.schema_dll]
        for entry in plan.values():
            inputs.extend(config.parent / entry[key] for key in ("background", "video", "poster") if entry.get(key))
            for item, key in (("cutout", "asset"), ("glass", "font")):
                if entry.get(item, {}).get(key):
                    inputs.append(config.parent / entry[item][key])
        protect_output(output, *inputs, args.report)
        protect_output(args.report, *inputs)
        ffmpeg = ffprobe = None
        if any(entry.get("video") for entry in plan.values()):
            ffprobe = binary("ffprobe", args.ffprobe, args.ffmpeg)
            ffmpeg = binary("ffmpeg", args.ffmpeg, ffprobe)
        output.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix=".yf-cinematic-", dir=output.parent) as tmp:
            staged = Path(tmp) / "验收稿.pptx"
            build(source, config, staged, original, canvas, slides, plan)
            report = verify_deck(original, read_package(staged), staged, plan, ffprobe, ffmpeg)
            if not report["ok"]:
                raise ValueError("；".join(report["errors"]))
            report["schema"] = schema_check(staged, args.schema_dll) if args.schema_dll else "结构和关系检查"
            if args.render_dir:
                render_dir = args.render_dir.resolve()
                protect_output(render_dir, output, args.report, *inputs)
                for i in range(1, len(slides) + 1):
                    protect_output(render_dir / f"pptx-s{i}.png", *inputs, output, args.report)
                rendering = render_pptx_to_pngs(staged, Path(tmp) / "frames", include_hidden=True, use_mupdf=True)
                if not rendering["ok"] or len(rendering["images"]) != len(slides):
                    raise ValueError(f"渲染页数不符或失败 {rendering.get('error', '')}")
                render_dir.mkdir(parents=True, exist_ok=True)
                images = []
                for name in rendering["images"]:
                    frame = Path(name)
                    target = render_dir / frame.name
                    shutil.copyfile(frame, target)
                    images.append(str(target))
                report["render"] = {**rendering, "images": images, "visual_review": "待逐页审查"}
            staged.replace(output)
        emit({**report, "source": str(source), "output": str(output)}, args.report)
    except (AttributeError, BadZipFile, ImportError, KeyError, OSError, PackageNotFoundError, TypeError, ValueError,
            ZeroDivisionError, etree.Error, subprocess.TimeoutExpired) as exc:
        parser.exit(2, f"电影级改版失败，{exc}\n")


if __name__ == "__main__":
    main()
