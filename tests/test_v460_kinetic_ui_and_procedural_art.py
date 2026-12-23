"""yf-PPT v4.6.0 回归测试：Apple/Linear 级高克制动效原语、matte-graphite 色板、linear-kinetic-hero 配方与纯标准库程序化视觉引擎。"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
ASSETS = REPO / "engine" / "assets"
for _p in (str(SCRIPTS), str(ENGINE)):
    if _p not in sys.path:
        sys.path.insert(0, _p)


class V460KineticUIAndProceduralArtTests(unittest.TestCase):
    def test_procedural_art_python_S_pure_stdlib_and_all_5_svg_styles(self) -> None:
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import procedural_art as pa; "
            "svgs = [pa.generate_art_svg(st, palette='matte-graphite', seed=7) for st in pa.ART_STYLES]; "
            "print(pa.SCHEMA_VERSION, len(pa.ART_STYLES), all(s.startswith('<svg') and s.rstrip().endswith('</svg>') for s in svgs))"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(proc.stdout.strip(), "yf-procedural-art/v1 5 True")

        import procedural_art as pa

        # 验证 5 套风格全部输出合法 XML SVG、带确定性 ID 前缀且同种子 100% 复现
        for st in pa.ART_STYLES:
            svg_a = pa.generate_art_svg(st, palette="matte-graphite", seed=42, quiet_side="left")
            svg_b = pa.generate_art_svg(st, palette="matte-graphite", seed=42, quiet_side="left")
            self.assertEqual(svg_a, svg_b)
            root = ET.fromstring(svg_a)
            self.assertEqual(root.get("data-yf-art-style"), st)
            self.assertEqual(root.get("data-yf-quiet-side"), "left")
            self.assertEqual(root.get("viewBox"), "0 0 1920 1080")

        with self.assertRaises(ValueError):
            pa.generate_art_svg("neon-slop-unknown")
        with self.assertRaises(ValueError):
            pa.generate_art_svg("thinking-orb", quiet_side="diagonal")

    def test_procedural_art_2k_png_and_cli_atomic_write(self) -> None:
        import procedural_art as pa
        from PIL import Image

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            svg_p = td / "orb.svg"
            png_p = td / "orb-2k.png"
            rc = pa.main([
                "--style", "thinking-orb",
                "--palette", "matte-graphite",
                "--out", str(svg_p),
                "--png-2k", str(png_p),
                "--compact",
            ])
            self.assertEqual(rc, 0)
            self.assertTrue(svg_p.is_file())
            self.assertTrue(png_p.is_file())
            self.assertNotIn(b"\r\n", svg_p.read_bytes())

            with Image.open(png_p) as im:
                self.assertEqual(im.size, (2560, 1440))
                self.assertEqual(im.mode, "RGB")
                # 验证左侧 Quiet-Zone 安全落字区保持极净哑光暗底（平均亮度 < 35）
                left_crop = im.crop((120, 260, 1100, 860)).convert("L")
                raw_px = left_crop.tobytes()
                avg_luma = sum(raw_px) / max(1, len(raw_px))
                self.assertLess(avg_luma, 35.0, f"左侧 Quiet-Zone 亮度偏高：{avg_luma:.1f}")

            # 其余 4 套 2K 渲染快速降尺寸冒烟校验（保持单测极速 < 0.5s）
            for st in ("liquid-metal", "edge-aurora", "precision-grid", "clay-totem"):
                p = td / f"{st}.png"
                res = pa.render_art_png_2k(st, p, palette="matte-graphite", width=320, height=180)
                self.assertTrue(res["ok"])
                self.assertTrue(p.is_file())

    def test_matte_graphite_palette_wcag_and_zero_tailwind(self) -> None:
        from motion_kit.palette import CURATED_PALETTES, detect_tailwind_hexes, wcag_contrast

        self.assertGreaterEqual(len(CURATED_PALETTES), 20)
        self.assertIn("matte-graphite", CURATED_PALETTES)
        pal = CURATED_PALETTES["matte-graphite"]
        self.assertEqual(pal["bg"], "#141414")
        self.assertEqual(pal["polarity"], "dark")
        self.assertEqual(detect_tailwind_hexes([pal["bg"], pal["ink"], pal["accent"]]), [])
        self.assertGreaterEqual(wcag_contrast(pal["ink"], pal["bg"]), 12.0)
        self.assertGreaterEqual(wcag_contrast(pal["accent"], pal["bg"]), 7.0)

    def test_deck_shell_v460_kinetic_primitives_and_capture_mode_fallbacks(self) -> None:
        css_src = (ASSETS / "deck_shell.css").read_text(encoding="utf-8")
        js_src = (ASSETS / "deck_shell.js").read_text(encoding="utf-8")

        for token in (
            "@property --yf-beam-angle",
            ".yf-border-beam",
            ".yf-texture-card",
            ".yf-spotlight",
            ".yf-edge-aurora",
            '[data-yf-fx="blur-reveal"]',
            '[data-yf-fx="metal-sheen"]',
            '[data-yf-fx="pixel-reveal"]',
            'body.capture-mode [data-yf-fx="metal-sheen"]',
            'body.capture-mode .yf-border-beam::before',
        ):
            self.assertIn(token, css_src, f"deck_shell.css 缺少 {token}")

        for token in (
            "parseOdometerTarget",
            "formatOdometerValue",
            "renderMonochromeOrbCanvas",
            "activateSlideKineticFx",
            'canvas[data-yf-orb="monochrome"]',
        ):
            self.assertIn(token, js_src, f"deck_shell.js 缺少 {token}")

        # 确认 JS 通过原生 node --check 语法校验
        proc = subprocess.run(["node", "--check", str(ASSETS / "deck_shell.js")], capture_output=True, text=True, timeout=10)
        self.assertEqual(proc.returncode, 0, proc.stderr)

    def test_linear_kinetic_hero_recipe_scaffold_and_v460_budget(self) -> None:
        import scene_recipes as sr

        self.assertIn("linear-kinetic-hero", sr.RECIPE_CATALOG)
        self.assertGreaterEqual(len(sr.RECIPE_CATALOG), 13)
        self.assertIn("matte-graphite", sr.ATMOSPHERE_TOKENS)

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "kinetic-deck"
            plan = {
                "title": "极简架构发布",
                "atmosphere": "matte-graphite",
                "slides": [
                    {
                        "recipe": "linear-kinetic-hero",
                        "art_style": "thinking-orb",
                        "title": "下一代光影架构引擎",
                        "subtitle": "克制微交互与程序化视觉协同",
                        "metrics": [
                            {"value": "60 fps", "label": "实时交互帧率"},
                            {"value": "2560px", "label": "程序化 2K 底图"},
                            {"value": "100%", "label": "原生可编辑对象"},
                        ],
                    }
                ],
            }
            summary = sr.scaffold_deck(out_dir, plan, overwrite=True)
            self.assertEqual(summary["slides"], 1)
            s01 = (out_dir / "web" / "slides" / "s01.html").read_text(encoding="utf-8")
            self.assertIn('data-yf-art-style="thinking-orb"', s01)
            self.assertIn('data-yf-fx="metal-sheen"', s01)
            self.assertIn('data-yf-fx="odometer"', s01)
            self.assertIn("yf-border-beam", s01)

        # 首稿入口预算与 v4.6.0 版本联动
        skill_bytes = (REPO / "SKILL.md").read_bytes()
        first_bytes = (REPO / "references" / "first-draft.md").read_bytes()
        self.assertNotIn(b"\r\n", skill_bytes)
        self.assertNotIn(b"\r\n", first_bytes)
        self.assertLessEqual(len(skill_bytes) + len(first_bytes), 5800)
        pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
        self.assertIn(f'version: "{pkg["version"]}"', skill_bytes.decode("utf-8"))
        self.assertRegex(skill_bytes.decode("utf-8"), r"(?:2\d|[3-9]\d)色板")


if __name__ == "__main__":
    unittest.main()
