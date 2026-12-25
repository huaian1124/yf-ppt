"""yf-ppt v4.12.0 单测：原生 2K 镜窗推拉变焦（data-yf-lens → <a:srcRect>）与电影导演一键编舞引擎。"""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for p in (str(SCRIPTS), str(ENGINE)):
    if p not in sys.path:
        sys.path.insert(0, p)

from PIL import Image, ImageDraw
from pptx import Presentation

import _motion_rules as mr
import build as build_mod
import director_engine as de
import html_to_pptx as h2p
import scene_recipes as sr


class V412LensZoomAndDirectorEngineTests(unittest.TestCase):
    def test_pure_stdlib_python_s_imports_for_v412(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import director_engine, scene_recipes; "
            "print(len(director_engine.list_director_styles()), len(scene_recipes.RECIPE_CATALOG), "
            "'macro-lens-zoom' in scene_recipes.RECIPE_CATALOG)"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, check=True)
        parts = proc.stdout.strip().split()
        self.assertEqual(parts[0], "4")
        self.assertGreaterEqual(int(parts[1]), 23)
        self.assertEqual(parts[2], "True")

    def test_native_lens_crop_preserves_full_res_shared_blob_and_writes_srcrect(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            img_p = td / "wide_2k.jpg"
            im = Image.new("RGB", (2560, 1440), (16, 18, 22))
            dr = ImageDraw.Draw(im)
            dr.ellipse([960, 420, 1600, 1020], fill=(212, 175, 114))
            im.save(img_p, "JPEG", quality=92)

            manifest = {
                "manifest_version": 1,
                "title": "原生 2K 镜窗推拉测试",
                "canvas": {"width": 1920, "height": 1080},
                "motion": "cinematic",
                "slides": [
                    {
                        "slideIdx": 1,
                        "backgroundColor": "rgb(14, 16, 19)",
                        "transition": "none",
                        "items": [
                            {
                                "kind": "img",
                                "src": "assets/wide_2k.jpg",
                                "rect": {"x": 112, "y": 144, "w": 1696, "h": 496},
                                "needsCapture": False,
                                "lensCrop": [0.0, 0.16, 0.0, 0.16],
                                "motion": {"morphId": "lens-hero"},
                            },
                            {
                                "kind": "text",
                                "lines": [
                                    {
                                        "x": 112, "y": 680, "w": 800, "h": 64,
                                        "runs": [{"text": "宽银幕全景", "fontSize": 48, "color": "rgb(244,245,247)"}],
                                    }
                                ],
                            },
                        ],
                    },
                    {
                        "slideIdx": 2,
                        "backgroundColor": "rgb(14, 16, 19)",
                        "transition": "morph",
                        "items": [
                            {
                                "kind": "img",
                                "src": "assets/wide_2k.jpg",
                                "rect": {"x": 108, "y": 156, "w": 960, "h": 760},
                                "needsCapture": False,
                                "lensCrop": [0.30, 0.18, 0.26, 0.20],
                                "motion": {"morphId": "lens-hero"},
                            },
                            {
                                "kind": "text",
                                "lines": [
                                    {
                                        "x": 1120, "y": 240, "w": 680, "h": 64,
                                        "runs": [{"text": "核心镜组特写", "fontSize": 48, "color": "rgb(244,245,247)"}],
                                    }
                                ],
                            },
                        ],
                    },
                ],
            }
            out_pptx = td / "lens.pptx"
            res = h2p.build_pptx_from_manifest(
                manifest,
                {"assets/wide_2k.jpg": img_p},
                out_pptx,
                allowed_root=td,
                serve_root=td,
            )
            self.assertTrue(res["ok"], res.get("issues"))

            prs = Presentation(out_pptx)
            p1 = next(sh for sh in prs.slides[0].shapes if sh.name == "!!lens-hero")
            p2 = next(sh for sh in prs.slides[1].shapes if sh.name == "!!lens-hero")
            # 必须共享同一张未降采样原图 Blob，PowerPoint 才执行真 60fps 镜窗推进
            self.assertEqual(p1.image.sha1, p2.image.sha1)
            self.assertAlmostEqual(p1.crop_top, 0.16, places=2)
            self.assertAlmostEqual(p2.crop_left, 0.30, places=2)
            self.assertAlmostEqual(p2.crop_right, 0.26, places=2)
            self.assertAlmostEqual(p2.crop_bottom, 0.20, places=2)

            metrics = mr._anchor_metrics(p1, p2, prs.slide_width, prs.slide_height)
            self.assertIsNotNone(metrics)
            self.assertGreater(metrics["crop_delta"], 0.15)
            self.assertNotEqual(metrics["action"], "换图")

    def test_deck_shell_js_and_extract_dom_wire_data_yf_lens(self) -> None:
        js_shell = (REPO / "engine" / "assets" / "deck_shell.js").read_text(encoding="utf-8")
        js_dom = (REPO / "engine" / "scripts" / "extract_slide_dom.js").read_text(encoding="utf-8")
        self.assertIn("syncLiveLensWindows", js_shell)
        self.assertIn("restoreDomForCapture", js_shell)
        self.assertIn("data-yf-lens", js_shell)
        self.assertIn("data-yf-lens", js_dom)
        self.assertIn("yf-lens-frame", js_dom)
        self.assertIn("imgItem.lensCrop", js_dom)

    def test_director_engine_zero_image_and_with_images_plus_build_cli(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            # 1) 零外图模式（纯标准库 procedural_art 自动兜底）
            deck_zero = td / "zero-img-deck"
            res_zero = de.direct_deck(
                deck_zero,
                {"title": "零图直出", "style": "executive-editorial"},
                overwrite=True,
            )
            self.assertTrue(res_zero["ok"])
            self.assertEqual(res_zero["slides"], 8)
            self.assertEqual(
                res_zero["transition_rhythm"],
                ["none", "morph", "morph", "fade", "morph", "morph-char", "morph", "fade"],
            )
            self.assertTrue((deck_zero / "web" / "assets" / "dir-hero-art.svg").is_file())
            s2_html = (deck_zero / "web" / "slides" / "s02.html").read_text(encoding="utf-8")
            s3_html = (deck_zero / "web" / "slides" / "s03.html").read_text(encoding="utf-8")
            self.assertIn("data-yf-lens=", s2_html)
            self.assertIn("data-yf-lens=", s3_html)

            # 2) 有原始图 + build.py direct CLI 集成
            raw_dir = td / "raw_media"
            raw_dir.mkdir()
            for idx, bg in enumerate(((14, 16, 20), (18, 22, 28), (242, 244, 248)), start=1):
                im = Image.new("RGB", (640, 360), bg)
                dr = ImageDraw.Draw(im)
                dr.ellipse([200, 140, 440, 340], fill=(212, 175, 114))
                im.save(raw_dir / f"0{idx}_art.jpg", "JPEG", quality=92)

            brief_p = td / "brief.json"
            brief_p.write_text(
                json.dumps({"title": "极境光学", "style": "flagship-launch"}, ensure_ascii=False),
                encoding="utf-8",
            )
            deck_cli = td / "cli-deck"
            build_mod.main(["direct", str(deck_cli), "--brief", str(brief_p), "--media-dir", str(raw_dir), "--overwrite"])
            self.assertTrue((deck_cli / "yf-deck.json").is_file())
            self.assertTrue((deck_cli / "web" / "assets" / "dir-hero-fg.png").is_file())
            self.assertTrue((deck_cli / "web" / "assets" / "dir-orbit-ring.png").is_file())
            self.assertTrue((deck_cli / "web" / "assets" / "dir-finale-blend.png").is_file())

        # 首稿入口预算与版本校验
        entry_bytes = (REPO / "SKILL.md").stat().st_size + (REPO / "references" / "first-draft.md").stat().st_size
        self.assertLessEqual(entry_bytes, 5800, f"首稿入口超限: {entry_bytes} > 5800")
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        parts_v = [int(x) for x in str(pkg["version"]).split(".")[:2]]
        self.assertGreaterEqual(tuple(parts_v), (4, 12))


if __name__ == "__main__":
    unittest.main()
