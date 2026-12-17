"""yf-PPT v4.0.0 回归测试：架构瘦身解耦、共享 _html_slots、deck_shell 独立前端资产与 C 键交互批注闭环。"""
from __future__ import annotations

import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[1]
SCRIPTS = REPO / "scripts"
ENGINE = REPO / "engine" / "scripts"
for _p in (REPO, SCRIPTS, ENGINE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import _craft_rules
import _font_map
import _html_slots
import _media_emit
import _motion_rules
import _box_table_emit
import deck_shell
import html_to_pptx
import review_notes
import verify_first_draft


class V400ArchitectureAndAnnotationsTests(unittest.TestCase):
    def test_html_slots_and_review_notes_stdlib_python_S(self) -> None:
        """共享 _html_slots 与 review_notes 保持 100% 纯标准库兼容 python -S，自闭合槽位展开准确。"""
        code = (
            f"import sys; sys.path.insert(0, {str(SCRIPTS)!r}); "
            "import _html_slots, review_notes; "
            "html = '<section class=\"slide\"><div data-yf-native-diagram=\"d1\" /></section>'; "
            "slots, cnt = _html_slots.scan_attr_slots(html, ('data-yf-native-diagram',)); "
            "rep = _html_slots.render_slot_replacement(html, slots[0][2], slots[0][3], slots[0][4], slots[0][5], '<svg/>'); "
            "out = _html_slots.apply_replacements(html, [rep]); "
            "rn = review_notes.parse_review_notes_payload({'notes': [{'page': 4, 'bbox_pct': [10, 20, 30, 15], 'comment': '微调'}, {'page': 2, 'bbox_pct': [5, 5, 20, 10], 'comment': '上移'}]}, total_slides=6); "
            "print(cnt, '<svg/></div>' in out, rn['only_slides_arg'])"
        )
        proc = subprocess.run([sys.executable, "-S", "-c", code], capture_output=True, text=True, timeout=15)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("1 True 2,4", proc.stdout)

    def test_review_notes_cli_and_validation(self) -> None:
        """review_notes.py 拒绝非法页码/空意见并正确生成中文修正清单与 --only-slides 参数。"""
        with self.assertRaises(ValueError):
            review_notes.parse_review_notes_payload({"notes": [{"page": 9, "bbox_pct": [0, 0, 10, 10], "comment": "越界"}]}, total_slides=5)
        with self.assertRaises(ValueError):
            review_notes.parse_review_notes_payload({"notes": [{"page": 1, "bbox_pct": [0, 0, 10, 10], "comment": "   "}]})
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "review-notes.json"
            p.write_text(
                json.dumps(
                    {
                        "schema": "yf-review-notes/v1",
                        "notes": [
                            {"id": "n-1", "page": 3, "bbox_pct": [12.5, 18.0, 40.0, 22.0], "comment": "图例偏右"},
                            {"id": "n-2", "page": 1, "bbox_pct": [8.0, 42.0, 50.0, 16.0], "comment": "标题上移 12px"},
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            loaded = review_notes.load_review_notes(p, total_slides=5)
            self.assertEqual(loaded["target_slides"], [1, 3])
            self.assertEqual(loaded["only_slides_arg"], "1,3")
            checklist = review_notes.format_review_checklist(loaded)
            self.assertIn("P3", checklist)
            self.assertIn("图例偏右", checklist)

    def test_decomposed_modules_and_deck_shell_js_node_check(self) -> None:
        """校验四大模块瘦身红线、node --check 静态语法通过及全部公共符号重导出零破坏。"""
        ds_lines = len((REPO / "engine" / "scripts" / "deck_shell.py").read_text(encoding="utf-8").splitlines())
        vfd_lines = len((REPO / "scripts" / "verify_first_draft.py").read_text(encoding="utf-8").splitlines())
        h2p_lines = len((REPO / "engine" / "scripts" / "html_to_pptx.py").read_text(encoding="utf-8").splitlines())
        self.assertLess(ds_lines, 1400, f"deck_shell.py 应已抽离前端资产（当前 {ds_lines} 行）")
        self.assertLess(vfd_lines, 1200, f"verify_first_draft.py 应已拆出规则模块（当前 {vfd_lines} 行）")
        self.assertLess(h2p_lines, 4000, f"html_to_pptx.py 应已拆出媒体/字体/表格模块（当前 {h2p_lines} 行）")

        shell_js = REPO / "engine" / "assets" / "deck_shell.js"
        shell_css = REPO / "engine" / "assets" / "deck_shell.css"
        self.assertTrue(shell_js.is_file() and shell_css.is_file())
        node_bin = shutil.which("node")
        if node_bin:
            chk = subprocess.run([node_bin, "--check", str(shell_js)], capture_output=True, text=True, timeout=15)
            self.assertEqual(chk.returncode, 0, chk.stderr)

        # 验证重导出符号与子模块完全一致
        self.assertIs(html_to_pptx.parse_css_color, _media_emit.parse_css_color)
        self.assertIs(html_to_pptx.map_fonts, _font_map.map_fonts)
        self.assertIs(html_to_pptx._emit_table_item, _box_table_emit._emit_table_item)
        self.assertIs(verify_first_draft._motion_review, _motion_rules._motion_review)
        self.assertIs(verify_first_draft._cluster_circular_hues, _craft_rules._cluster_circular_hues)

    def test_c_key_interactive_annotation_playwright_e2e(self) -> None:
        """实测 deck.html 按 C 键进入批注模式、拖拽框选第 2 页坏区、保存批注并导出结构化 review-notes.json。"""
        from playwright.sync_api import sync_playwright

        html_doc = deck_shell.assemble_deck_html(
            slides=[
                {"html": "<div style='padding:120px;font-size:64px'>封面测试页</div>", "bg": "#12151C"},
                {"html": "<div style='padding:120px;font-size:56px'>第二页待批注区域</div>", "bg": "#F6F7F9"},
                {"html": "<div style='padding:120px;font-size:56px'>第三页尾页</div>", "bg": "#12151C"},
            ],
            title="v4.0 批注闭环实测",
            theme={"motion": "refined"},
        )
        with tempfile.TemporaryDirectory() as td:
            out_html = Path(td) / "deck.html"
            out_html.write_text(html_doc, encoding="utf-8")
            with sync_playwright() as p:
                browser = html_to_pptx._launch_chromium(p)
                try:
                    page = browser.new_page(viewport={"width": 1280, "height": 720})
                    page.goto(out_html.as_uri(), wait_until="load")
                    # 跳至第 2 页并按 C 开启批注模式
                    page.evaluate("window.deckApi.goTo(2, { instant: true })")
                    page.keyboard.press("c")
                    self.assertTrue(page.evaluate("document.body.classList.contains('yf-annot-open')"))

                    # 在舞台中拖拽框选坏区
                    stage_box = page.locator("#deck-stage").bounding_box()
                    self.assertIsNotNone(stage_box)
                    x1 = stage_box["x"] + stage_box["width"] * 0.15
                    y1 = stage_box["y"] + stage_box["height"] * 0.20
                    x2 = stage_box["x"] + stage_box["width"] * 0.55
                    y2 = stage_box["y"] + stage_box["height"] * 0.45
                    page.mouse.move(x1, y1)
                    page.mouse.down()
                    page.mouse.move(x2, y2, steps=5)
                    page.mouse.up()

                    page.locator("#yf-annot-input").fill("标题偏低，需上移 16px")
                    page.locator("#yf-annot-save").click()

                    exported = page.evaluate("window.deckApi.getReviewNotes()")
                    self.assertEqual(exported["schema"], "yf-review-notes/v1")
                    self.assertEqual(exported["target_slides"], [2])
                    self.assertEqual(exported["only_slides_arg"], "2")
                    self.assertEqual(len(exported["notes"]), 1)
                    note = exported["notes"][0]
                    self.assertEqual(note["page"], 2)
                    self.assertEqual(note["comment"], "标题偏低，需上移 16px")
                    bx, by, bw, bh = note["bbox_pct"]
                    self.assertTrue(10.0 <= bx <= 20.0 and 15.0 <= by <= 25.0, note["bbox_pct"])
                    self.assertTrue(35.0 <= bw <= 45.0 and 20.0 <= bh <= 30.0, note["bbox_pct"])

                    # 按 Escape 退出批注模式
                    page.keyboard.press("Escape")
                    self.assertFalse(page.evaluate("document.body.classList.contains('yf-annot-open')"))

                    # 用 review_notes.py 端到端校验导出的 JSON 载荷
                    parsed = review_notes.parse_review_notes_payload(exported, total_slides=3)
                    self.assertEqual(parsed["only_slides_arg"], "2")
                finally:
                    browser.close()


if __name__ == "__main__":
    unittest.main()
