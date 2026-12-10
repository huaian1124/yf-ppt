"""生成可编辑的原生小组汇报、章节圆窗和双段收尾。"""
from __future__ import annotations

import argparse
from io import BytesIO
from math import cos, radians, sin
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

SKILL = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(SKILL / "scripts/morph"), str(SKILL / "engine/scripts")]
from common import emit, json_in, protect_output
from html_to_pptx import _apply_slide_timing, _apply_slide_transition


INK = "0C181F"
PANEL = "132830"
EDGE = "3C645F"
WHITE = "F7F1E5"
MUTED = "BED2D1"
TEAL = "91D8C5"
AMBER = "FFD08F"
FONT = "Microsoft YaHei"
CANVAS = (1920, 1080)


def px(value):
    return Emu(round(value * 6350))


def text_value(item, field, maximum):
    value = item.get(field)
    if (not isinstance(value, str) or not value.strip() or len(value.strip()) > maximum
            or any(not char.isprintable() for char in value)):
        raise ValueError(f"{field} 需要 1–{maximum} 个可打印字符。")
    return value.strip()


def fields(item, required, optional=()):
    if not isinstance(item, dict) or item.keys() - (required.keys() | set(optional)):
        raise ValueError(f"对象字段与示例不符，必填项为 {', '.join(required)}。")
    return {field: text_value(item, field, length) for field, length in required.items()}


def read_plan(source):
    raw = json_in(source)
    shared = fields(raw, {"title": 14, "subtitle": 48, "byline": 32}, ("chapters", "closing", "image"))
    image_paths = set()
    blobs = {}

    def photo(spec):
        value = spec.get("image")
        if value is None:
            return None
        if not isinstance(value, str) or not value.strip():
            raise ValueError("image 需要真实的本地 JPEG 或 PNG 路径。")
        path = (source.parent / value).resolve()
        if not path.is_file() or path.suffix.casefold() not in {".jpg", ".jpeg", ".png"}:
            raise ValueError(f"找不到可用的 JPEG 或 PNG：{path}")
        if path not in blobs:
            blobs[path] = path.read_bytes()
            image_paths.add(path)
        return blobs[path]

    chapters = raw.get("chapters")
    closing = raw.get("closing")
    if not isinstance(chapters, list) or not 2 <= len(chapters) <= 4:
        raise ValueError("chapters 需要 2–4 章。")
    if not isinstance(closing, list) or len(closing) != 2:
        raise ValueError("closing 需要两段，依次写结论和下一步。")
    hero = photo(raw)
    sections = []
    for chapter in chapters:
        section = fields(chapter, {"title": 14, "lead": 54}, ("points", "image"))
        points = chapter.get("points")
        if not isinstance(points, list) or not 2 <= len(points) <= 3:
            raise ValueError("每章 points 需要 2–3 项。")
        limit = 46 if len(points) == 3 else 58
        section["points"] = [fields(point, {"title": 12, "text": limit}) for point in points]
        section["image"] = photo(chapter) or hero
        sections.append(section)
    beats = []
    for shot in closing:
        beat = fields(shot, {"title": 12, "text": 44}, ("image",))
        beat["image"] = photo(shot) or hero
        beats.append(beat)
    return shared, sections, beats, image_paths


def text(slide, value, bounds, size, color=WHITE, *, bold=False, name=None, headline=False):
    if headline:
        # 预留字体替换时的宽度差，避免只剩一个汉字掉到下一行。
        units = sum(1 if not char.isascii() or char in "MW@" else .65 for char in value)
        size = min(size, (bounds[2] - 20) / (2.08 * units))
    box = slide.shapes.add_textbox(*(px(v) for v in bounds))
    if name:
        box.name = name
    frame = box.text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.line_spacing = 1.12
    run = paragraph.add_run()
    run.text = value
    font = run.font
    font.name, font.size, font.bold = FONT, Pt(size), bold
    font.color.rgb = RGBColor.from_string(color)
    east_asian = OxmlElement("a:ea")
    east_asian.set("typeface", FONT)
    run._r.get_or_add_rPr().append(east_asian)
    return box


def shape(slide, kind, bounds, fill, name=None):
    item = slide.shapes.add_shape(kind, *(px(v) for v in bounds))
    color_shape(item, fill)
    if name:
        item.name = name
    return item


def color_shape(item, fill):
    item.fill.solid()
    item.fill.fore_color.rgb = RGBColor.from_string(fill)
    item.line.fill.background()


def photo_shape(slide, artwork, bounds, name, *, circle=False, focus=.5):
    if artwork is None:
        return shape(slide, MSO_SHAPE.OVAL if circle else MSO_SHAPE.RECTANGLE, bounds, PANEL, name)
    picture = slide.shapes.add_picture(BytesIO(artwork), *(px(v) for v in bounds))
    picture.name = name
    image_w, image_h = picture.image.size
    aspect = bounds[2] / bounds[3]
    if image_w / image_h > aspect:
        fraction = aspect * image_h / image_w
        left = min(1 - fraction, max(0, focus - fraction / 2))
        picture.crop_left, picture.crop_right = left, 1 - fraction - left
    else:
        picture.crop_top = picture.crop_bottom = (1 - image_w / image_h / aspect) / 2
    if circle:
        picture.auto_shape_type = MSO_SHAPE.OVAL
    return picture


def window(slide, artwork, x, y, diameter, index, *, rotation=0.0, shadow=False):
    name = f"!!圆窗{index}"
    inset = diameter * .08
    pic = photo_shape(slide, artwork, (x + inset, y + inset, diameter - 2 * inset, diameter - 2 * inset),
                      f"{name}-画面", circle=True, focus=(.69, .81, .57, .72)[index - 1])
    if rotation:
        pic.rotation = float(rotation) % 360.0
    if shadow:
        from motion_kit.ooxml import set_outer_shadow
        set_outer_shadow(pic, "lens-soft")

    def position(degrees, radius):
        angle = radians(degrees)
        return round(5000 + radius * cos(angle)), round(5000 + radius * sin(angle))

    for part, (start, sweep, color) in enumerate((
        (-74, 70, TEAL), (4, 78, EDGE), (91, 91, AMBER), (192, 83, EDGE),
    ), 1):
        arc = [start + sweep * i / 16 for i in range(17)]
        vertices = [position(degree, 4900) for degree in arc]
        vertices.extend(position(degree, 4520) for degree in reversed(arc))
        builder = slide.shapes.build_freeform(*vertices[0], scale=px(diameter) / 10000)
        builder.add_line_segments(vertices[1:], close=True)
        ring = builder.convert_to_shape(px(x), px(y))
        ring.name = f"{name}-弧{part}"
        color_shape(ring, color)
        if rotation:
            ring.rotation = float(rotation) % 360.0
        if shadow:
            from motion_kit.ooxml import set_outer_shadow
            set_outer_shadow(ring, "lens-soft")


def add_slide(deck, notes):
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(INK)
    slide.notes_slide.notes_text_frame.text = notes
    return slide


def marker(slide, label, current, total):
    text(slide, label, (112, 76, 1270, 46), 18, TEAL, bold=True)
    shape(slide, MSO_SHAPE.RECTANGLE, (112, 143, 1694, 1.5), EDGE)
    text(slide, f"{current:02d} / {total:02d}", (1660, 995, 160, 35), 16, MUTED)


def compose(shared, chapters, closing, static=False, style="classic"):
    cinema = str(style or "classic").strip().lower() == "cinema"
    deck = Presentation()
    deck.slide_width, deck.slide_height = map(px, CANVAS)
    deck.core_properties.title, deck.core_properties.author = shared["title"], "yf-PPT"
    total = 4 + len(chapters) * 2
    morph_pages = []

    def switch(slide, morph=False, dur=None):
        if not static:
            mode = _apply_slide_transition(
                slide, "morph" if morph else "fade",
                dur if dur is not None else ((960 if cinema else 820) if morph else (480 if cinema else 360)),
            )
            if mode == "morph":
                morph_pages.append(len(deck.slides))

    cover = add_slide(deck, shared["subtitle"])
    marker(cover, shared["byline"], 1, total)
    window(cover, chapters[0]["image"], 1036, 164, 752, 1, rotation=0.0, shadow=cinema)
    text(cover, shared["title"], (112, 303, 918, 200), 58, bold=True, headline=True)
    text(cover, shared["subtitle"], (118, 513, 830, 190), 25, MUTED)

    agenda = add_slide(deck, "按目录介绍分组安排，再进入第一章。")
    marker(agenda, shared["title"], 2, total)
    text(agenda, "汇报路线", (112, 204, 790, 100), 45, bold=True)
    stride = 1696 / len(chapters)
    diameter = min(348, stride - 92)
    for i, chapter in enumerate(chapters, 1):
        left = 112 + (i - 1) * stride
        window(agenda, chapter["image"], left + (stride - diameter) / 2, 342, diameter, i,
               rotation=(-45.0 if cinema else 0.0), shadow=cinema)
        text(agenda, f"{i:02d}", (left + 18, 738, 95, 38), 18, AMBER, bold=True)
        text(agenda, chapter["title"], (left + 18, 792, stride - 46, 143), 25, bold=True)
    switch(agenda, morph=True)

    for i, chapter in enumerate(chapters, 1):
        chapter_mark = f"第 {i:02d} 章"
        # cinema 模式使用全局旋转锚点实现全片无断点 Morph，且奇偶章左右重心交替
        anchor_id = 1 if cinema else i
        mirror = cinema and (i % 2 == 0)
        focus = add_slide(deck, chapter["lead"])
        marker(focus, chapter_mark, len(deck.slides), total)
        window(focus, chapter["image"], 124 if mirror else 1045, 161, 716, anchor_id,
               rotation=(i * 45.0 if cinema else 0.0), shadow=cinema)
        tx = 920 if mirror else 112
        text(focus, chapter["title"], (tx, 307, 888, 206), 53, bold=True, headline=True)
        text(focus, chapter["lead"], (tx + 4, 516, 795, 190), 25, MUTED)
        switch(focus, morph=(True if cinema else i == 1))

        detail = add_slide(deck, "\n".join(item["text"] for item in chapter["points"]))
        marker(detail, chapter_mark, len(deck.slides), total)
        text(detail, chapter["title"], (112, 200, 1690, 116), 41, bold=True)
        win_x = 1236 if mirror else 133
        window(detail, chapter["image"], win_x, 335, 545, anchor_id,
               rotation=(i * 45.0 + 45.0 if cinema else 0.0), shadow=cinema)
        width, left = 1028, (112 if mirror else 780)
        height = 184 if len(chapter["points"]) == 3 else 219
        for order, item in enumerate(chapter["points"], 1):
            top = 337 + (order - 1) * (height + 20)
            shape(detail, MSO_SHAPE.RECTANGLE, (left, top, width, height), PANEL)
            text(detail, f"{order:02d}", (left + 30, top + 30, 65, 44), 18, AMBER, bold=True)
            text(detail, item["title"], (left + 109, top + 24, width - 145, 60), 23, bold=True)
            text(detail, item["text"], (left + 109, top + 91, width - 160, height - 98), 18, MUTED)
        switch(detail, morph=True)

    for i, beat in enumerate(closing, 1):
        slide = add_slide(deck, f"{beat['title']}。{beat['text']}")
        photo_shape(slide, beat["image"], (0, 0, *CANVAS), "收尾底图")
        if cinema:
            from motion_kit.ooxml import add_gradient_scrim
            add_gradient_scrim(slide, (0, 0, 1120, 1080), color_hex=INK, peak_alpha=0.64,
                               mid_alpha=0.30, direction="left", name="!!收尾渐隐暗晕", z="front")
            top_y = 380 if i == 1 else 490
            text(slide, "01 / 02" if i == 1 else "02 / 02", (1660, 960, 160, 40), 16, MUTED)
            shape(slide, MSO_SHAPE.RECTANGLE, (125, top_y + 132, 84, 1.5), WHITE)
            title = text(slide, beat["title"], (125, top_y, 760, 120), 54, bold=False, name="收尾标题", headline=True)
            line = text(slide, beat["text"], (125, top_y + 162, 680, 160), 22, MUTED, name="收尾短句")
            switch(slide, morph=False, dur=520)
            if not static:
                d0 = 900 if i == 1 else 550
                _apply_slide_timing(slide, [
                    {"spid": title.shape_id, "anim": "cinema-fade", "order": 1, "delay_ms": d0, "dur_ms": 850},
                    {"spid": line.shape_id, "anim": "cinema-fade", "order": 2, "delay_ms": d0 + 350, "dur_ms": 850},
                ], {"enter": 850, "stagger": 0})
        else:
            shape(slide, MSO_SHAPE.RECTANGLE, (0, 0, 768, 1080), INK, "!!收尾文字底")
            text(slide, "结论" if i == 1 else "下一步", (110, 113, 590, 58), 20, TEAL, bold=True)
            shape(slide, MSO_SHAPE.RECTANGLE, (111, 362, 93, 3), AMBER)
            title = text(slide, beat["title"], (104, 420, 610, 195), 43, bold=True, name="收尾标题", headline=True)
            line = text(slide, beat["text"], (110, 650, 564, 178), 21, MUTED, name="收尾短句")
            switch(slide)
            if not static:
                _apply_slide_timing(slide, [
                    {"spid": title.shape_id, "anim": "fade", "order": 1, "delay_ms": 520},
                    {"spid": line.shape_id, "anim": "fade", "order": 2, "delay_ms": 680},
                ], {"enter": 320, "stagger": 0})
    return deck, {
        "slides": total, "morph_pages": morph_pages, "closing_pages": [total - 1, total],
        "closing_mode": "static" if static else ("cinema-fade" if cinema else "delayed-fade"),
        "style": "cinema" if cinema else "classic",
    }


def save(deck, output):
    output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output.parent, prefix=".yf-report-", suffix=".pptx", delete=False) as stream:
        staged = Path(stream.name)
    try:
        deck.save(staged)
        with ZipFile(staged) as archive:
            if archive.testzip() is not None:
                raise ValueError("暂存 PPTX 包的校验失败。")
        if len(Presentation(staged).slides) != len(deck.slides):
            raise ValueError("暂存 PPTX 的页数不一致。")
        staged.replace(output)
    finally:
        staged.unlink(missing_ok=True)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", type=Path, required=True, help="小组汇报 JSON")
    parser.add_argument("--out", type=Path, required=True, help="生成的 PPTX")
    parser.add_argument("--static", action="store_true", help="输出完整静态演示")
    parser.add_argument("--style", choices=("classic", "cinema"), default="classic",
                        help="动效风格：classic（默认兼容）或 cinema（旋转圆窗+全连Morph+无缝电影暗晕）")
    args = parser.parse_args(argv)
    try:
        if args.out.suffix.casefold() != ".pptx":
            raise ValueError("输出路径需要 .pptx 后缀。")
        plan, chapters, beats, images = read_plan(args.source)
        protect_output(args.out, args.source, *images)
        deck, receipt = compose(plan, chapters, beats, args.static, style=args.style)
        save(deck, args.out)
        emit({"ok": True, "output": str(args.out), **receipt})
    except (KeyError, OSError, ValueError) as exc:
        parser.exit(2, f"无法生成小组汇报：{exc}\n")


if __name__ == "__main__":
    main()
