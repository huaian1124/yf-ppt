"""从发行包的原创素材重建三页高刷可编辑演示。"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import subprocess
import sys

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parents[1] / "scripts"
sys.path[:0] = [str(SCRIPTS), str(SCRIPTS / "cinematic")]
from group_report import px, shape, text
from video import binary

SCENES = (
    ("rings", ("basalt-blue.jpg",), "潮线以外", "看潮线如何绕过礁岸",
     "环带从小到大，三层各自转动，并分别露出海浪和岩石。"),
    ("spotlight", ("basalt-dawn.jpg",), "让光指路", "跟光点找到岸线",
     "跟随光点扫过海岸，画面展开后再观察完整的岸线。"),
    ("window", ("basalt-blue.jpg", "basalt-dawn.jpg"), "同一扇窗", "在固定窗内对照光线",
     "边框为固定参照，弧形遮罩依次露出风暴和晨光画面。"),
)


def run(script, *args):
    subprocess.run([sys.executable, "-B", "-X", "utf8", str(SCRIPTS / "cinematic" / script),
                    *map(str, args)], check=True)


def native_deck(directory, media):
    deck = Presentation()
    deck.slide_width, deck.slide_height = px(1920), px(1080)
    pages = {}
    for index, (effect, _, title, description, note) in enumerate(SCENES, 1):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape(slide, MSO_SHAPE.RECTANGLE, (104, 361, 492, 316), "0B1E36", "文字底板")
        shape(slide, MSO_SHAPE.RECTANGLE, (140, 405, 36, 4), "EFBA79", "定位线")
        text(slide, f"{index:02d}  /  海岸观测", (192, 390, 367, 44), 16, "EFBA79", name="段落题头")
        text(slide, title, (139, 448, 420, 118), 52, "F4F7F8", bold=True, name="主标题", headline=True)
        text(slide, description, (142, 573, 425, 55), 19, "CCDDE4", name="说明")
        slide.notes_slide.notes_text_frame.text = note
        pages[str(index)] = {"chapter": title, "video": (media / (effect + ".mp4")).relative_to(directory).as_posix(),
                             "poster": (media / (effect + ".png")).relative_to(directory).as_posix(),
                             "opaque_panel": "文字底板", "kicker": "段落题头"}
    source = directory / "潮线以外-原生底稿.pptx"
    config = directory / "三式高刷-配置.json"
    deck.save(source)
    config.write_text(json.dumps({"slides": pages}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return source, config


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", required=True, type=Path)
    parser.add_argument("--ffmpeg")
    parser.add_argument("--ffprobe")
    args = parser.parse_args()
    ffmpeg = binary("ffmpeg", args.ffmpeg)
    ffprobe = binary("ffprobe", args.ffprobe, ffmpeg)
    directory = args.out_dir.resolve()
    media = directory / "高刷片段"
    media.mkdir(parents=True, exist_ok=True)
    for effect, images, _, _, _ in SCENES:
        inputs = [item for name in images for item in ("--image", HERE / name)]
        run("motion.py", "--effect", effect, *inputs, "--out", media / (effect + ".mp4"),
            "--poster", media / (effect + ".png"), "--ffmpeg", ffmpeg, "--ffprobe", ffprobe)
    source, config = native_deck(directory, media)
    run("build.py", "--in", source, "--config", config, "--out", directory / "潮线以外-1080p120.pptx",
        "--report", directory / "三式高刷-验收.json", "--ffmpeg", ffmpeg, "--ffprobe", ffprobe)


if __name__ == "__main__":
    main()
