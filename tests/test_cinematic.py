from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

try:
    from lxml import etree
    from PIL import Image, ImageDraw
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.enum.shapes import MSO_SHAPE
except ImportError:
    Image = None


SKILL = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL / "scripts/cinematic"
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


@unittest.skipUnless(Image, "电影级测试需要 Pillow 和 python-pptx。")
class CinematicTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def cli(self, script, *args):
        from tests._inproc import call_script_argv

        run = call_script_argv(SCRIPTS / script, [*map(str, args)])
        self.assertEqual(run.returncode, 0, run.stderr + run.stdout)
        return json.loads(run.stdout)

    def test_asset_alpha_hole_and_dark_subject(self):
        self.assertTrue((SCRIPTS / "assets.py").is_file(), "缺少原生蒙版素材入口")
        glass = self.root / "玻璃.png"
        result = self.cli("assets.py", "glass", "--out", glass, "--size", "960x480", "--number", "02")
        x, y, w, h = result["hole_bbox_px"]
        with Image.open(glass) as card:
            self.assertEqual(card.size, (960, 480))
            self.assertEqual(card.getpixel((350, 260))[3], 219)
            self.assertEqual(card.getchannel("A").crop((x, y, x + w, y + h)).getextrema()[0], 0)
        try:
            import cv2  # noqa: F401
            import scipy  # noqa: F401
        except ImportError:
            self.skipTest("暗底抠图测试需要 scipy 和 OpenCV。")
        raw, cut = self.root / "暗底.png", self.root / "主体.png"
        source = Image.new("RGB", (120, 96), (10, 10, 12))
        painter = ImageDraw.Draw(source)
        painter.rectangle((24, 20, 98, 82), fill=(156, 164, 175))
        painter.rectangle((43, 36, 81, 68), fill=(10, 10, 12))
        source.save(raw)
        self.cli("assets.py", "cutout", "--in", raw, "--out", cut)
        with Image.open(cut) as foreground:
            self.assertEqual(foreground.getpixel((0, 0))[3], 0)
            self.assertEqual(foreground.getpixel((60, 50)), (10, 10, 12, 255))

    def test_native_deck_preserves_content_and_writes_two_transition_tracks(self):
        self.assertTrue((SCRIPTS / "build.py").is_file(), "缺少电影级原生改版入口")
        ffmpeg = os.environ.get("YF_PPT_FFMPEG") or shutil.which("ffmpeg")
        ffprobe = os.environ.get("YF_PPT_FFPROBE") or shutil.which("ffprobe")
        if not ffmpeg or not ffprobe:
            self.skipTest("原生视频烟测需要 ffmpeg 和 ffprobe。")
        source, output = self.root / "原稿.pptx", self.root / "成品.pptx"
        deck = Presentation()
        deck.slide_width, deck.slide_height = 12192000, 6858000
        for i in range(4):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            kicker = slide.shapes.add_textbox(450000, 530000, 3300000, 400000)
            kicker.name, kicker.text = "题头", f"测试第 {i + 1} 页"
            panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 455000, 1600000, 5000000, 1300000)
            panel.name, panel.text = "容器", "保留文字"
            body = slide.shapes.add_textbox(490000, 3800000, 4500000, 530000)
            body.name, body.text = "正文", "测量与记录"
            slide.notes_slide.notes_text_frame.text = f"讲者说明 {i + 1}"
        slide = deck.slides[1]
        table = slide.shapes.add_table(3, 2, 850000, 2450000, 3600000, 1300000)
        table.name = "数据表"
        table.table.cell(0, 0).text = "变量"
        data = CategoryChartData()
        data.categories = ["甲", "乙", "丙"]
        data.add_series("温度", (21, 22, 26))
        data.add_series("相对湿度", (45, 51, 57))
        chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE, 6000000, 2400000, 4800000, 2900000, data)
        chart.name = "双轴图"
        chart.chart.has_legend = True
        deck.slides[3]._element.set("show", "0")
        deck.save(source)
        input_clip, clip, poster = (self.root / part for part in ("源.mp4", "背景.mp4", "首帧.png"))
        subprocess.run([ffmpeg, "-nostdin", "-v", "error", "-f", "lavfi", "-i",
                        "testsrc2=size=320x180:rate=30", "-t", "0.45", "-c:v", "libx264", "-color_range", "pc",
                        str(input_clip)],
                       check=True, timeout=25)
        self.cli("video.py", "--in", input_clip, "--out", clip, "--poster", poster,
                 "--ffmpeg", ffmpeg, "--ffprobe", ffprobe)
        high_input, high_clip, high_poster = (self.root / name for name in ("高刷源.mp4", "高刷.mp4", "高刷首帧.png"))
        subprocess.run([ffmpeg, "-nostdin", "-v", "error", "-f", "lavfi", "-i",
                        "testsrc2=size=1920x1080:rate=120", "-frames:v", "24", "-c:v", "libx264",
                        "-preset", "ultrafast", str(high_input)], check=True, timeout=30)
        high = self.cli("video.py", "--in", high_input, "--out", high_clip, "--poster", high_poster,
                        "--preset", "1080p120", "--ffmpeg", ffmpeg, "--ffprobe", ffprobe)
        self.assertEqual((high["preset"], high["size"], high["fps"], high["level"]),
                         ("1080p120", [1920, 1080], 120, 51))
        decoded = subprocess.check_output([ffprobe, "-v", "error", "-count_frames", "-select_streams", "v:0",
                                           "-show_entries", "stream=nb_read_frames", "-of", "json", str(high_clip)],
                                          encoding="utf-8", timeout=25)
        self.assertEqual(json.loads(decoded)["streams"][0]["nb_read_frames"], "24")
        scene = self.root / "场景.png"
        Image.new("RGB", (320, 180), "#0F2942").save(scene)
        config = self.root / "配置.json"
        content = {"chapter": "方法", "background": scene.name,
                   "glass": {"box": [62, 66, 1790, 908], "number": "01"}, "motions": ["容器", "正文"]}
        config.write_text(json.dumps({"slides": {
            "1": {"chapter": "开场", "video": clip.name, "poster": poster.name,
                  "opaque_panel": "容器", "kicker": "题头"},
            "2": {**content, "tables": ["数据表"], "charts": {"双轴图": {"secondary": [1], "hide_legend": True}}},
            "3": content,
            "4": {"chapter": "收束", "video": high_clip.name, "poster": high_poster.name,
                  "opaque_panel": "容器", "kicker": "题头"},
        }}, ensure_ascii=False), encoding="utf-8")
        sdk = os.environ.get("YF_PPT_SCHEMA_DLL")
        schema_args = ["--schema-dll", sdk] if sdk else []
        report = self.cli("build.py", "--in", source, "--config", config, "--out", output,
                          "--ffprobe", ffprobe, *schema_args)
        self.assertTrue(report["ok"])
        self.assertEqual(report["hidden_pages"], [4])
        self.assertEqual(report["text_mismatch_parts"], [])
        self.assertEqual(report["pages"]["1"]["video"]["preset"], "720p60")
        self.assertEqual(report["pages"]["4"]["video"]["preset"], "1080p120")
        self.assertTrue(report["pages"]["4"]["video"]["poster_matches_first_frame"])
        with ZipFile(output) as archive:
            first, second, third = (etree.fromstring(archive.read(f"ppt/slides/slide{i}.xml")) for i in (1, 2, 3))
            self.assertEqual(first.xpath("string(.//p:cMediaNode/@mute)", namespaces=NS), "1")
            self.assertEqual(first.xpath("string(.//p:cMediaNode/p:cTn/@repeatCount)", namespaces=NS), "indefinite")
            self.assertEqual(first.xpath("string(.//p:cmd/@cmd)", namespaces=NS), "playFrom(0.0)")
            self.assertFalse(first.xpath(".//p:cTn[@presetClass='entr']", namespaces=NS))
            self.assertEqual(second.xpath("string(.//p14:prism/@isContent)", namespaces=NS), "1")
            self.assertTrue(second.xpath("./p:cSld/p:bg/p:bgPr/a:blipFill", namespaces=NS))
            self.assertEqual(third.xpath("string(.//p159:morph/@option)", namespaces=NS), "byObject")
            self.assertEqual(third.xpath("string(.//mc:Choice/p:transition/@p14:dur)", namespaces=NS), "550")
            chart_xml = etree.fromstring(archive.read("ppt/charts/chart1.xml"))
            self.assertEqual(len(chart_xml.xpath(".//c:valAx", namespaces=NS)), 2)
            self.assertFalse(chart_xml.xpath(".//c:legend", namespaces=NS))
            self.assertFalse(second.xpath(".//a:tableStyleId", namespaces=NS))
            self.assertEqual(len(second.xpath(".//a:tr[2]/a:tc/a:tcPr/a:lnT/a:solidFill", namespaces=NS)), 2)
