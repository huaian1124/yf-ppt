"""重复媒体的缓存必须限定到同一对媒体部件。"""
from io import BytesIO
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

from lxml import etree
from PIL import Image
from pptx import Presentation

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
with patch.object(sys, "path", [str(SCRIPTS / "cinematic"), str(SCRIPTS / "morph"), *sys.path]):
    import audit as cinematic
    from common import NS, Slide
    from native import MEDIA_TYPE, movie


def png(color):
    result = BytesIO()
    Image.new("RGB", cinematic.POSTER, color).save(result, format="PNG")
    return result.getvalue()


class SharedMediaTests(unittest.TestCase):
    def test_shared_pair_decodes_once_and_new_poster_is_still_checked(self):
        deck = Presentation()
        slides = []
        for number in range(1, 4):
            base = deck.slides.add_slide(deck.slide_layouts[6])
            root = etree.fromstring(etree.tostring(base._element))
            slide = Slide(number, str(number), f"ppt/slides/slide{number}.xml", root)
            movie(slide, (deck.slide_width, deck.slide_height), "rId10", "rId11", "rId12")
            slides.append(slide)
        good = png("#143c78")
        parts = {"ppt/media/clip.mp4": b"test input",
                 "ppt/media/good.png": good, "ppt/media/wrong.png": png("#421311")}
        known = {}
        expected = {"fps": 60}
        video = etree.Element("Relationship", Id="rId10", Target="../media/clip.mp4", Type=NS["r"] + "/video")
        embedded = etree.Element("Relationship", Id="rId11", Target="../media/clip.mp4", Type=MEDIA_TYPE)
        poster = etree.Element("Relationship", Id="rId12", Target="../media/good.png", Type=NS["r"] + "/image")

        def decoded_frame(_, frame, __):
            frame.write_bytes(good)

        with (
            patch.object(cinematic, "rels", return_value=[video, embedded, poster]),
            patch.object(cinematic, "inspect_video", return_value=expected) as probe,
            patch.object(cinematic, "first_frame", side_effect=decoded_frame) as decode,
        ):
            results = [cinematic.inspect_movie(parts, slide, "ffprobe", "ffmpeg", known) for slide in slides[:2]]
            self.assertEqual(results[0], results[1])
            self.assertTrue(results[0]["poster_matches_first_frame"])
            self.assertEqual(probe.call_count, 1)
            self.assertEqual(decode.call_count, 1)

            poster.set("Target", "../media/wrong.png")
            with self.assertRaisesRegex(ValueError, "第 3 页.*首帧不一致"):
                cinematic.inspect_movie(parts, slides[2], "ffprobe", "ffmpeg", known)
            self.assertEqual(probe.call_count, 2)
            self.assertEqual(decode.call_count, 2)

            poster.set("Target", "../media/good.png")
            video.set("Type", NS["r"] + "/image")
            with self.assertRaisesRegex(ValueError, "第 3 页.*关系不正确"):
                cinematic.inspect_movie(parts, slides[2], "ffprobe", "ffmpeg", known)
            self.assertEqual(probe.call_count, 2)


if __name__ == "__main__":
    unittest.main()
