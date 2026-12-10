from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from native_motion import transition
from scripts.verify_first_draft import audit


class FirstDraftTests(TestCase):
    def test_visible_native_motion_is_required_between_presented_pages(self):
        with TemporaryDirectory() as scratch:
            path = Path(scratch) / "draft.pptx"
            deck = Presentation()
            first = deck.slides.add_slide(deck.slide_layouts[6])
            hidden = deck.slides.add_slide(deck.slide_layouts[6])
            hidden._element.set("show", "false")
            last = deck.slides.add_slide(deck.slide_layouts[6])
            for slide, title, offset in ((first, "开场", 1), (last, "正文", 2)):
                slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text = title
                anchor = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(offset), Inches(3), Inches(1), Inches(1))
                anchor.name = "!!焦点"
            transition(last, 820)
            deck.save(path)
            report = audit(path)
            self.assertTrue(report["ok"], report["errors"])
            self.assertEqual(report["visible_slides"], 2)
            self.assertEqual(report["pages"][-1]["moved_anchors"], ["!!焦点"])

            anchor.left = Inches(1)
            deck.save(path)
            result = audit(path)
            self.assertFalse(result["ok"])
            self.assertTrue(any("1→3" in error and "发生位移" in error for error in result["errors"]))
