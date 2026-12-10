"""生成分瓣、摆光与窗景连续联动的原生 PPTX。"""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from group_report import CANVAS, add_slide, fields, px, save, shape, text
from group_report import _apply_slide_transition, emit, json_in, protect_output

BLUE = "06151D"
WHITE = "F5F4EA"
SILVER = "BCDBDF"
GOLD = "F5CE94"
TEAL = "75E6DA"

RING_POSES = (
    ((1350, 526, 746, -17), (1350, 526, 475, 22)),
    ((1190, 535, 1090, 16), (1247, 550, 694, -23)),
)
DIALS = ((320, 563), (747, 563), (1174, 563), (1601, 563))
LAMP = ((1210, 536), (1530, 492), (1250, 560))
SWEEP = (2020, 1618, 510, -276, -276)
DURATIONS = (980, 920, 940, 800, 1040, 780, 940, 880, 780)
CHAPTERS = ("潮线", "逆光", "窗景", "对照")
LIGHT_DIAL = 1
PHOTO_SIZE = (1920, 1080)
BEATS = 10


def load(path):
    data = json_in(path)
    plan = fields(data, {"label": 10}, ("images", "pages"))
    pages, files = data.get("pages"), data.get("images")
    if not isinstance(files, list) or len(files) != 2 or not all(isinstance(value, str) and value for value in files):
        raise ValueError("images 需要两张图片，依次用于基础海岸和窗景。")
    if not isinstance(pages, list) or len(pages) != BEATS:
        raise ValueError(f"pages 需要 {BEATS} 个连续画面。")
    scenes = [fields(page, {"title": 12, "text": 29, "notes": 108}) for page in pages]
    return plan["label"], [(path.parent / file).resolve(strict=True) for file in files], scenes


def element(name, parent=None, **attrs):
    node = OxmlElement(name)
    for key, value in attrs.items():
        node.set(qn(key) if ":" in key else key, str(value))
    if parent is not None:
        parent.append(node)
    return node


def jpeg(src, size, center=(.5, .5), *, dark_left=False):
    with Image.open(src) as original:
        image = ImageOps.exif_transpose(original).convert("RGB")
        image = ImageOps.fit(image, size, Image.Resampling.LANCZOS, centering=center)
        if dark_left:
            # 阅读区随照片保存，放映端少合成一张全屏透明图层。
            width, height = size
            sample = Image.new("L", (width, 1))
            sample.putdata([round(185 * max(0, 1 - x / (width * .59))) for x in range(width)])
            tint = Image.new("RGB", size, (6, 20, 28))
            image = Image.composite(tint, image, sample.resize((width, height)))
        data = BytesIO()
        image.save(data, format="JPEG", quality=92, optimize=True)
        return data.getvalue()


def spotlight_matte():
    # 羽化层始终是同一张小静态图，放映时只移动、缩放该对象。
    side = 768
    mask = Image.radial_gradient("L").resize((side, side))
    ramp = []
    for value in range(256):
        t = max(0, min(1, (value - 19) / 27))
        ramp.append(round(232 * t * t * (3 - 2 * t)))
    rgba = Image.new("RGBA", mask.size, (3, 11, 17))
    rgba.putalpha(mask.point(ramp))
    blob = BytesIO()
    rgba.save(blob, format="PNG", optimize=True)
    return blob.getvalue()


def picture(slide, blob, bounds, name):
    item = slide.shapes.add_picture(BytesIO(blob), *(px(value) for value in bounds))
    item.name = name
    return item


def fill_photo(slide, shape_obj, blob):
    props = shape_obj._element.spPr
    old = props.find(qn("a:solidFill"))
    _, rel = slide.part.get_or_add_image_part(BytesIO(blob))
    fill = element("a:blipFill", rotWithShape=1)
    element("a:blip", fill, **{"r:embed": rel})
    element("a:fillRect", element("a:stretch", fill))
    old.addnext(fill)
    props.remove(old)


def ring(slide, crop, band, slot, cx, cy, width, angle):
    bounds = (cx - width / 2, cy - width / 2, width, width)
    arc = shape(slide, MSO_SHAPE.BLOCK_ARC, bounds, SILVER, f"!!{band}圆环{slot+1}")
    # 调整值使用 OOXML 角度单位。分瓣的旋转中心与圆环圆心相同。
    arc.adjustments[0] = (slot * 90 + 3) * .6
    arc.adjustments[1] = (slot * 90 + 86) * .6
    arc.adjustments[2] = .165 if band == "外" else .12
    arc.rotation = angle % 360
    fill_photo(slide, arc, crop)


def line(slide, coords, color, width, name):
    obj = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(px(value) for value in coords))
    obj.name = name
    obj.line.color.rgb = RGBColor.from_string(color)
    obj.line.width = Pt(width)
    return obj


def lamp_matte(slide, mask, frame):
    index = frame - 3
    cx, cy = LAMP[index]
    size = (3190, 3740, 4260)[index]
    offset = 82 if frame == 5 else 0
    item = picture(slide, mask, (cx - size/2 - offset, cy - size/2, size, size), "!!摆光遮罩")
    if frame == 5:
        # 在放大过程中卸去旧的暗场，避免把整张透明遮罩扩大到万像素。
        element("a:alphaModFix", item._element.find(".//" + qn("a:blip")), amt=0)


def lamp_track(slide, frame):
    # 光点从第二个目录圆窗起步，随窗框入场从画面右上方退出。
    if frame == 2:
        cx, cy = DIALS[LIGHT_DIAL]
        ax, ay = cx - 23, cy - 94
    elif frame == 6:
        cx, cy = 1990, 108
        ax, ay = 1880, -72
    else:
        cx, cy = LAMP[frame - 3]
        ax, ay = 1324, -30
    line(slide, (ax, ay, cx, cy), GOLD, 2.0, "!!悬线")
    shape(slide, MSO_SHAPE.OVAL, (cx-9, cy-9, 18, 18), "FFF0C8", "!!光点")


def directory(slide, crop, alternate):
    # 先摆全套圆窗，再按上一页的外环、内环顺序添加对应环瓣。
    for index, (x, y) in enumerate(DIALS):
        outline = GOLD if index == LIGHT_DIAL else "60A6A5"
        circle = shape(slide, MSO_SHAPE.OVAL, (x-156, y-156, 312, 312), "12303B", f"目录圆窗{index+1}")
        circle.line.color.rgb = RGBColor.from_string(outline)
        circle.line.width = Pt(1.4)
        if index == 3:
            fill_photo(slide, circle, alternate)

    for band, diameter in (("外", 301), ("内", 241)):
        for index, (x, y) in enumerate(DIALS):
            tilt = 90 - 12*index if band == "外" else -18*index
            ring(slide, crop, band, index, x, y, diameter, tilt)


def freeform(slide, vertices, left, top, fill, name):
    builder = slide.shapes.build_freeform(*vertices[0], scale=px(1))
    builder.add_line_segments(vertices[1:], close=True)
    item = builder.convert_to_shape(px(left), px(top))
    item.name = name
    item.fill.solid()
    item.fill.fore_color.rgb = RGBColor.from_string(fill)
    item.line.fill.background()
    return item


def window(slide, image, frame):
    step = frame - 5
    left = SWEEP[step]
    rim = ((276, 0), (221, 52), (146, 142), (81, 249), (37, 370), (11, 469),
           (0, 540), (11, 611), (37, 710), (81, 831), (146, 938), (221, 1028), (276, 1080))
    fill_photo(slide, freeform(slide, [*rim, (2248, 1080), (2248, 0)], left, 0, BLUE, "!!晨光弧幕"), image)
    # 开始时边框从画面外收进，换景两页共用同一组固定参照。
    inset = (0, 1, 1, 1, 0)[step]
    top, side = 75 * inset, 59 * inset
    shade = "071017"
    panels = (
        ((-60, -100+top, 2040, 100), "上缘"), ((-60, 1080-top, 2040, 100), "下缘"),
        ((-100+side, 0, 100, 1080), "左缘"), ((1920-side, 0, 100, 1080), "右缘"),
    )
    for geometry, label in panels:
        shape(slide, MSO_SHAPE.RECTANGLE, geometry, shade, f"!!窗框{label}")
    for side_name, anchor in (("顶", top), ("底", 1080-top)):
        line(slide, (side, anchor, 1920-side, anchor), "638C8F", 1.0, f"!!窗框{side_name}线")


def captions(slide, label, scene, frame):
    # 目录用上部标题，其余页把文字放到主体移动区之外。
    layout = {
        0: (109, 316, 756, 66), 1: (112, 398, 654, 53), 2: (112, 152, 1280, 43),
        3: (114, 343, 698, 50), 4: (116, 390, 755, 51), 5: (114, 342, 748, 51),
        6: (117, 366, 702, 50), 7: (112, 404, 698, 46), 8: (115, 360, 760, 53),
        9: (113, 301, 820, 56),
    }
    left, top, width, font = layout[frame]
    color = GOLD if frame >= 3 else TEAL
    text(slide, label, (left, top-73, 530, 47), 17, color, bold=True, name="!!主题标签")
    text(slide, scene["title"], (left-4, top, width, 132), font, WHITE, bold=True, name="!!主标题", headline=True)
    detail = 164 if frame == 0 else 110 if frame == 2 else 144
    text(slide, scene["text"], (left, top+detail, width, 115), 23, SILVER, name="!!一句说明")
    length = 145 + 19 * frame
    shape(slide, MSO_SHAPE.RECTANGLE, (left, top-18, length, 3), color, "!!标题引导线")


def stage(deck, assets, scene, label, frame):
    base, crop, alternate, mask = assets
    slide = add_slide(deck, scene["notes"])
    drift = max(0, frame - 1)
    background = ((-16 * drift, -22 - 3*drift, 2214, 1245) if frame < 6 else (-22, -18, 1964, 1105))
    picture(slide, base, background, "!!海岸底图")
    if frame <= 1:
        for band, (x, y, diameter, tilt) in zip(("外", "内"), RING_POSES[frame]):
            for i in range(4):
                ring(slide, crop, band, i, x, y, diameter, tilt + i * (3 if frame else 1))
    elif frame == 2:
        directory(slide, crop, alternate)
    elif frame <= 5:
        ox, oy = LAMP[frame-3]
        for index in range(4):
            ring(slide, crop, "外", index, ox, oy, 315+50*(frame-3), 37*index+15*frame)
        lamp_matte(slide, mask, frame)

    if frame >= 5:
        window(slide, alternate, frame)
    if 2 <= frame <= 6:
        lamp_track(slide, frame)
    captions(slide, label, scene, frame)

    if frame == 2:
        for index, ((x, y), chapter) in enumerate(zip(DIALS, CHAPTERS)):
            ink = GOLD if index == LIGHT_DIAL else WHITE
            caption = text(slide, f"0{index+1}  {chapter}", (x-116, y+169, 232, 56), 19, ink, bold=True)
            caption.fill.solid()
            caption.fill.fore_color.rgb = RGBColor.from_string("102832")
            caption.text_frame.word_wrap = False
            caption.text_frame.margin_top = px(6)
            caption.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    return slide


def transition(slide, duration, wait=None):
    _apply_slide_transition(slide, "morph", duration)
    ns = {"p": qn("p:sld").split("}")[0][1:],
          "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}
    node = slide._element.find("mc:AlternateContent", ns)
    fallback = node.find("mc:Fallback/p:transition", ns)
    fallback.remove(fallback.find("p:fade", ns))
    element("p:push", fallback, dir="l")
    if wait is not None:
        for item in node.iter(qn("p:transition")):
            item.set("advTm", str(wait))


def compose(label, images, scenes, auto=False):
    deck = Presentation()
    deck.slide_width, deck.slide_height = map(px, CANVAS)
    deck.core_properties.title, deck.core_properties.author = scenes[0]["title"], "yf-PPT"
    base, alternate = images
    assets = (jpeg(base, PHOTO_SIZE, dark_left=True), jpeg(base, (720,720), (.74,.5)),
              jpeg(alternate, (1920, 923)), spotlight_matte())
    for frame, scene in enumerate(scenes):
        slide = stage(deck, assets, scene, label, frame)
        if frame:
            wait = max(DURATIONS[frame-1]+440, 1520) if auto and frame < BEATS-1 else None
            transition(slide, DURATIONS[frame-1], wait)
        else:
            _apply_slide_transition(slide, "fade", 260)
            if auto:
                slide._element.find(qn("p:transition")).set("advTm", "2050")
    return deck


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--in", dest="source", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--auto", action="store_true", help="按时序连续放映，结尾页停留")
    args = parser.parse_args()
    try:
        if args.out.suffix.lower() != ".pptx":
            raise ValueError("输出必须为 .pptx。")
        label, images, scenes = load(args.source)
        protect_output(args.out, args.source, *images)
        deck = compose(label, images, scenes, args.auto)
        save(deck, args.out)
        emit({"slides": BEATS, "native_morph": BEATS-1, "video": 0, "output": str(args.out)})
    except (KeyError, TypeError, OSError, ValueError) as error:
        parser.exit(2, f"原生动态稿生成失败：{error}\n")


if __name__ == "__main__":
    main()
