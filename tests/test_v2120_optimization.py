"""v2.12.0 全面体检修复、8 种原生图表、OOXML 动效字体与渲染稳定性回归测试。"""
from __future__ import annotations

from contextlib import redirect_stdout
import importlib.util
from io import BytesIO, StringIO
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml.ns import qn

REPO = Path(__file__).resolve().parents[1]
for _p in (REPO, REPO / "scripts", REPO / "engine" / "scripts"):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import aesthetic_audit
import export_images
from motion_kit import palette
from motion_kit.ooxml import (
    NS_MC,
    add_decision_action_finale,
    add_open_orbit_ring,
    set_bookend_blinds_transition,
)
from scripts import build, setup_runtime
from tests import run_all
import verify_deck
import verify_first_draft


def _load_morph_module(mod_name: str, file_name: str):
    morph_dir = str(REPO / "scripts" / "morph")
    if morph_dir not in sys.path:
        sys.path.insert(0, morph_dir)
    if mod_name in sys.modules:
        return sys.modules[mod_name]
    spec = importlib.util.spec_from_file_location(mod_name, REPO / "scripts" / "morph" / file_name)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    sys.modules[mod_name] = mod
    try:
        spec.loader.exec_module(mod)
    except Exception:
        sys.modules.pop(mod_name, None)
        raise
    return mod


morph_common = _load_morph_module("common", "common.py")
morph_build = _load_morph_module("_yf_morph_build", "build.py")


class V2120OptimizationTests(unittest.TestCase):
    def test_dark_palette_chart_colors_explicit_bg_and_bidirectional_contrast(self) -> None:
        dark_pal = palette.build_aesthetic_palette("#C67B30", polarity="dark", bg_hex="#151311")
        self.assertEqual(dark_pal["surfaces"]["surface_1"], "#151311")
        self.assertEqual(dark_pal["chart_ink"], dark_pal["semantic"]["text_primary"])
        self.assertEqual(dark_pal["chart_gridline"], dark_pal["semantic"]["gridline"])
        self.assertGreaterEqual(
            palette.wcag_contrast(dark_pal["chart_ink"], dark_pal["surfaces"]["surface_1"]), 7.0
        )
        # 深色三级表面严格递增明度
        l1 = palette.hex_to_oklch(dark_pal["surfaces"]["surface_1"])[0]
        l2 = palette.hex_to_oklch(dark_pal["surfaces"]["surface_2"])[0]
        l3 = palette.hex_to_oklch(dark_pal["surfaces"]["surface_3"])[0]
        self.assertTrue(l1 < l2 < l3, (l1, l2, l3))

        # apple-keynote 低彩度显式浅灰底保留原值且中性灰不过度蓝偏
        apple = palette.build_aesthetic_palette("#0062CE", polarity="light", bg_hex="#F5F5F7")
        self.assertEqual(apple["surfaces"]["surface_1"], "#F5F5F7")
        _, c200, _ = palette.hex_to_oklch(apple["neutral_scale"]["200"])
        self.assertLess(c200, 0.005)

        # 状态色均经过 WCAG >= 4.5 校准
        for pal_obj in (dark_pal, apple):
            for key in ("status_ok", "status_warn", "status_err"):
                self.assertGreaterEqual(pal_obj["contrast_report"][key], 4.5)

        # 中间调背景双向搜索可寻得 >= 4.5 对比度（单向向上搜索无法达标，反向压暗可达标）
        mid_bg = "#7F7F7F"
        fixed = palette.ensure_contrast_hex("#8A8A8A", mid_bg, 4.5)
        self.assertGreaterEqual(palette.wcag_contrast(fixed, mid_bg), 4.5)

    def test_line_chart_label_bg_nested_and_flat_compat_and_8_chart_types(self) -> None:
        dark_pal = palette.build_aesthetic_palette("#C67B30", polarity="dark", bg_hex="#151311")
        expected_s2 = dark_pal["surfaces"]["surface_2"].lstrip("#").upper()

        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        px_scale = prs.slide_width / 1920
        py_scale = prs.slide_height / 1080

        # 1. 嵌套 palette 下暗底折线图标签衬底读 surfaces.surface_2，而非刺眼 #FDFBF7
        s_line = prs.slides.add_slide(prs.slide_layouts[6])
        build.pptx_chart(
            s_line,
            {
                "id": "line_dark",
                "type": "line",
                "box": [100, 120, 900, 480],
                "categories": ["Q1", "Q2", "Q3"],
                "series": [{"name": "吞吐", "values": [12, 25, 38]}],
            },
            px_scale,
            py_scale,
            palette=dark_pal,
        )
        xml_dark = s_line.shapes[0].chart._chartSpace.xml
        self.assertIn(expected_s2, xml_dark)
        self.assertNotIn("FDFBF7", xml_dark)

        # 2. 向下兼容旧平铺 palette 字典
        s_flat = prs.slides.add_slide(prs.slide_layouts[6])
        build.pptx_chart(
            s_flat,
            {
                "id": "line_flat",
                "type": "line",
                "box": [100, 120, 900, 480],
                "categories": ["A", "B"],
                "series": [{"name": "值", "values": [1, 2]}],
            },
            px_scale,
            py_scale,
            palette={"surface_2": "#EAE6DF", "accent": "#B84A27"},
        )
        self.assertIn("EAE6DF", s_flat.shapes[0].chart._chartSpace.xml)

        # 3. 全部 8 种图表均可生成且可保存序列化
        all_kinds = ("column", "stacked_column", "bar", "stacked_bar", "line", "area", "doughnut", "pie")
        for kind in all_kinds:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            series = [{"name": "A", "values": [30, 50, 20]}]
            if kind in ("stacked_column", "stacked_bar", "area"):
                series.append({"name": "B", "values": [15, 25, 35]})
            build.pptx_chart(
                slide,
                {
                    "id": f"chart_{kind}",
                    "type": kind,
                    "box": [100, 100, 820, 460],
                    "categories": ["阶段一", "阶段二", "阶段三"],
                    "series": series,
                },
                px_scale,
                py_scale,
                palette=dark_pal,
            )
            self.assertEqual(len(slide.shapes), 1)
        buf = BytesIO()
        prs.save(buf)
        self.assertGreater(len(buf.getvalue()), 4096)

        with self.assertRaisesRegex(ValueError, "类型不支持"):
            build.pptx_chart(
                prs.slides.add_slide(prs.slide_layouts[6]),
                {"id": "bad", "type": "radar_unknown", "box": [0, 0, 500, 400], "categories": ["A"],
                 "series": [{"name": "S", "values": [1]}]},
                px_scale,
                py_scale,
            )

    def test_decision_finale_true_stagger_accent_bar_shadow_and_ea_font(self) -> None:
        for polarity, bg_hex, surf_hex in (("dark", "151311", "23201D"), ("light", "F5F5F7", "FFFFFF")):
            with self.subTest(polarity=polarity):
                prs = Presentation()
                prs.slide_width = 12192000
                prs.slide_height = 6858000
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                add_decision_action_finale(
                    slide,
                    (1920, 1080),
                    headline="批准 Q3 产线扩容方案",
                    summary="三项核心交付于本月末闭环。",
                    actions=[
                        {"action": "锁定核心 BOM 采购", "owner": "供应链", "due": "周五", "tag": "最高优"},
                        {"action": "完成压测基线回归", "owner": "质量组", "due": "下周二", "tag": "进行中"},
                        {"action": "冻结固件 v2.4 接口", "owner": "系统组", "due": "下周五", "tag": "待评审"},
                    ],
                    polarity=polarity,
                    bg_hex=bg_hex,
                    surface_hex=surf_hex,
                    font_name="Noto Sans SC",
                    stagger=True,
                )
                names = {sh.name for sh in slide.shapes}
                self.assertIn("!!decision-accent-bar", names)

                # 面板柔影不使用硬编码冷蓝 071324，且浅底不退化为白影 F5F5F7/FFFFFF
                panel = next(sh for sh in slide.shapes if sh.name == "!!decision-panel")
                shdw = panel._element.find(f".//{qn('a:outerShdw')}/{qn('a:srgbClr')}")
                self.assertIsNotNone(shdw)
                self.assertNotIn(shdw.get("val"), ("071324", "F5F5F7", "FFFFFF"))

                # 文本与胶囊均写入 <a:ea typeface="Noto Sans SC"/>
                act0 = next(sh for sh in slide.shapes if sh.name == "!!decision-act-0")
                tag0 = next(sh for sh in slide.shapes if sh.name == "!!decision-tag-0")
                for sh in (act0, tag0):
                    ea = sh._element.find(f".//{qn('a:ea')}")
                    self.assertIsNotNone(ea)
                    self.assertEqual(ea.get("typeface"), "Noto Sans SC")

                # 真逐行交错延迟：140, 270, 400 ms（不再全部 180ms）
                xml_str = slide._element.xml
                delays = sorted({int(m) for m in re.findall(r'delay="(\d+)"', xml_str) if int(m) > 0})
                self.assertEqual(delays, [140, 270, 400])

    def test_bookend_blinds_ignorable_and_orbit_ring_stroke_branch(self) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_bookend_blinds_transition(slide, direction="vert", dur_ms=1100)
        ign = slide._element.get(f"{{{NS_MC}}}Ignorable", "")
        self.assertIn("p14", ign.split())

        arc_no_stroke = add_open_orbit_ring(slide, 960, 540, 400, stroke_pt=0.0, name="!!orbit-0")
        arc_stroked = add_open_orbit_ring(slide, 960, 540, 400, stroke_pt=2.0, color_hex="B84A27", name="!!orbit-2")
        self.assertIsNotNone(arc_no_stroke._element.find(f".//{qn('a:ln')}/{qn('a:noFill')}"))
        ln_solid = arc_stroked._element.find(f".//{qn('a:ln')}/{qn('a:solidFill')}/{qn('a:srgbClr')}")
        self.assertIsNotNone(ln_solid)
        self.assertEqual(ln_solid.get("val"), "B84A27")

    def test_aesthetic_audit_p95_p05_and_neutral_overview_bg(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            # 几乎全灰（128）但带极细 1% 极白/极黑边框：旧 P99-P01 会被骗过，新 P95-P05 必检出 flat_warning
            im = Image.new("RGB", (480, 270), (128, 128, 128))
            draw = ImageDraw.Draw(im)
            draw.rectangle((0, 0, 479, 2), fill=(255, 255, 255))
            draw.rectangle((0, 267, 479, 269), fill=(0, 0, 0))
            im.save(d / "s01.png")

            res = aesthetic_audit.audit_render_dir(d, write_overviews=True)
            row = res["pages"][0]
            self.assertIn("p05", row)
            self.assertIn("p95", row)
            self.assertTrue(row["flat_warning"])
            self.assertIn("P05=", res["warnings"][0])
            with Image.open(d / "overview-color.png") as ov:
                self.assertEqual(ov.getpixel((0, 0)), (24, 24, 28))

    def test_tool_leak_regex_allows_product_and_live_demo_but_blocks_placeholders(self) -> None:
        self.assertIsNone(verify_first_draft.TOOL_LEAK_RE.search("现场 Product Demo 演示链路"))
        self.assertIsNone(verify_first_draft.TOOL_LEAK_RE.search("Live Demo 延迟实测 38ms"))
        self.assertIsNone(verify_first_draft.TOOL_LEAK_RE.search("春季 Demo Day 路演议程"))
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("DEMO · 时间管理"))
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("yf-PPT v2.12.0 自测样例"))
        self.assertIsNotNone(verify_first_draft.TOOL_LEAK_RE.search("封面 DEMO 水印"))

    def test_verify_deck_libreoffice_profile_mupdf_aspect_ratio_and_keynote_sort(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fake_pptx = root / "deck.pptx"
            fake_pptx.write_bytes(b"fake")
            out_dir = root / "out"
            captured_cmds: list[list[str]] = []

            class FakePix:
                def __init__(self, w: int, h: int):
                    self.width = w
                    self.height = h
                    self.samples = bytes([120, 130, 140]) * (w * h)

            class FakePage:
                def __init__(self, w: float, h: float):
                    self.rect = SimpleNamespace(width=w, height=h)

                def get_pixmap(self, matrix, alpha=False, annots=False):
                    return FakePix(round(self.rect.width * matrix.a), round(self.rect.height * matrix.d))

            class FakeDoc:
                def __init__(self, pages):
                    self._pages = pages

                def __enter__(self):
                    return self._pages

                def __exit__(self, *a):
                    return False

            class FakePyMuPDF:
                @staticmethod
                def Matrix(sx, sy):
                    return SimpleNamespace(a=sx, d=sy)

                @staticmethod
                def open(_path):
                    # 第 1 页 4:3，第 2 页 9:16 竖屏
                    return FakeDoc([FakePage(800.0, 600.0), FakePage(540.0, 960.0)])

            def fake_run(cmd, **_kwargs):
                captured_cmds.append(cmd)
                outdir = Path(cmd[cmd.index("--outdir") + 1])
                (outdir / "deck.pdf").write_bytes(b"%PDF-1.4")
                return SimpleNamespace(returncode=0, stderr="", stdout="")

            with (
                patch.object(verify_deck, "find_soffice", return_value="soffice"),
                patch.object(verify_deck.subprocess, "run", side_effect=fake_run),
                patch.dict(sys.modules, {"pymupdf": FakePyMuPDF}),
            ):
                res = verify_deck.render_pptx_to_pngs(fake_pptx, out_dir, include_hidden=False, use_mupdf=True)

            self.assertTrue(res["ok"])
            # 即使 include_hidden=False 也始终传入独立 -env:UserInstallation
            self.assertTrue(any(arg.startswith("-env:UserInstallation=") for arg in captured_cmds[0]))
            # 4:3 等比输出 1440x1080，9:16 竖屏等比输出 1080x1920，不再强拉 1920x1080
            with Image.open(out_dir / "pptx-s1.png") as im1:
                self.assertEqual(im1.size, (1440, 1080))
            with Image.open(out_dir / "pptx-s2.png") as im2:
                self.assertEqual(im2.size, (1080, 1920))

        # 验证 Keynote 分支源码采用数字页号排序而非字典序
        src = (REPO / "engine" / "scripts" / "verify_deck.py").read_text(encoding="utf-8")
        self.assertNotIn('pages = sorted(tmp_dir.glob("slide-*.png"))', src)

    def test_export_images_level6_encoder_and_32m_budget(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp)
            refs = deck / "assets" / "reference"
            refs.mkdir(parents=True)
            (deck / "yf-deck.json").write_text('{"slides":[{},{}]}', encoding="utf-8")
            for idx, col in ((1, (20, 40, 80)), (2, (80, 40, 20))):
                Image.new("RGB", (1920, 1080), col).save(refs / f"s{idx}.png")

            orig_save = Image.Image.save
            seen_kwargs: list[dict] = []

            def spy_save(self_im, fp, *args, **kwargs):
                seen_kwargs.append(dict(kwargs))
                return orig_save(self_im, fp, *args, **kwargs)

            with patch.object(Image.Image, "save", spy_save):
                res = export_images.export_deck_images(deck, ratio="16:9")

            self.assertEqual(res["count"], 2)
            self.assertTrue(seen_kwargs)
            for kw in seen_kwargs:
                self.assertEqual(kw.get("compress_level"), 6)
                self.assertNotIn("optimize", kw)
            receipt = json.loads(export_images.zip_receipt_path(deck / "dist" / "images.zip").read_text(encoding="utf-8"))
            self.assertTrue(receipt["encoder"].startswith("png-level6-v2:"))
            src = (REPO / "engine" / "scripts" / "export_images.py").read_text(encoding="utf-8")
            self.assertIn("32_000_000", src)

    def test_morph_atomic_write_and_json_import(self) -> None:
        self.assertTrue(hasattr(morph_build, "json"))
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "out.pptx"
            target.write_bytes(b"original-pptx")
            # 写入有效包成功替换
            morph_common.write_package(target, {morph_common.CONTENT_TYPES: b"<Types/>", "a.txt": b"ok"})
            with ZipFile(target) as zf:
                self.assertEqual(zf.read("a.txt"), b"ok")
            # 中途写失败保留原件且不遗留 .yf-pkg-*.tmp
            good_bytes = target.read_bytes()
            with self.assertRaises(KeyError):
                morph_common.write_package(target, {"missing_ct.txt": b"x"})
            self.assertEqual(target.read_bytes(), good_bytes)
            self.assertEqual(list(Path(tmp).glob(".yf-pkg-*.tmp")), [])

    def test_setup_runtime_skip_browser_and_cache_key_isolation(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / ".yf-ppt-runtime"
            binary = path / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
            binary.parent.mkdir(parents=True)
            binary.touch()

            with (
                patch.object(sys, "argv", ["setup_runtime.py", folder, "--mode", "build", "--skip-browser"]),
                patch.object(setup_runtime.subprocess, "run") as run_skip,
                redirect_stdout(StringIO()),
            ):
                self.assertEqual(setup_runtime.main(), 0)
            cmds_skip = [c.args[0] for c in run_skip.call_args_list]
            self.assertEqual(len(cmds_skip), 1)
            self.assertFalse(any("playwright" in cmd and "chromium" in cmd for cmd in cmds_skip))

            # 去掉 --skip-browser 再次执行不应误命中跳过缓存，须补装 Chromium
            with (
                patch.object(sys, "argv", ["setup_runtime.py", folder, "--mode", "build"]),
                patch.object(setup_runtime.subprocess, "run") as run_full,
                redirect_stdout(StringIO()),
            ):
                self.assertEqual(setup_runtime.main(), 0)
            cmds_full = [c.args[0] for c in run_full.call_args_list]
            self.assertTrue(any("playwright" in cmd and "chromium" in cmd for cmd in cmds_full))

    def test_run_all_captures_subprocess_timeout(self) -> None:
        exc = subprocess.TimeoutExpired(cmd=["python", "slow.py"], timeout=180, output=b"partial", stderr=b"err")
        with patch.object(run_all.subprocess, "run", side_effect=exc):
            res = run_all._run_job("test_slow", ["python", "slow.py"], REPO)
        self.assertFalse(res["ok"])
        self.assertEqual(res["returncode"], 124)
        self.assertIn("超时", res["output"])

    def test_v2120_docs_and_skill_routing_integrity(self) -> None:
        skill_md = (REPO / "SKILL.md").read_text(encoding="utf-8")
        m_desc = re.search(r"^description: (.+)$", skill_md, re.M)
        self.assertIsNotNone(m_desc)
        for token in ("slides", "presentation", "deck"):
            self.assertIn(token, m_desc.group(1))
        self.assertIn("references/aesthetic-mastery.md", skill_md)
        self.assertIn("references/antigravity.md", skill_md)
        self.assertTrue((REPO / "references" / "aesthetic-mastery.md").is_file())
        ag_md = (REPO / "references" / "antigravity.md").read_text(encoding="utf-8")
        self.assertIn("9009", ag_md)
        self.assertIn("--skip-browser", ag_md)
        self.assertNotIn("ASUS", ag_md)
        self.assertNotIn("Administrator", ag_md)


if __name__ == "__main__":
    unittest.main()
