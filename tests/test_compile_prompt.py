from pathlib import Path
import json
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest


SCRIPTS = Path(__file__).resolve().parents[1] / "engine/scripts"


class PromptTests(unittest.TestCase):
    def test_six_sections_share_style_and_keep_verifier_text_contract(self):
        sys.path.insert(0, str(SCRIPTS))
        from verify_deck import extract_prompt_text_lines

        with TemporaryDirectory() as folder:
            root = Path(folder)
            style, page, output = (root / filename for filename in ("style.json", "s01.json", "s01.txt"))
            style.write_text(json.dumps({"ref_roles": "图 1 定稿封面，只继承材质", "style_dna": "浅纸纤维与墨蓝"}),
                             encoding="utf-8")
            payload = {"shot": "特写", "scene": "桌面上展示采样模块", "layout": "左图右文",
                       "texts": [["主标题", "一张图解释采样"], ["数据", "【实测】42 Hz"]]}
            page.write_text(json.dumps(payload), encoding="utf-8")
            cmd = [sys.executable, "-X", "utf8", str(SCRIPTS / "compile_prompt.py"), str(style), str(page)]
            run = subprocess.run(cmd, capture_output=True, encoding="utf-8")
            self.assertEqual(run.returncode, 0, run.stderr)
            saved = output.read_bytes()
            prompt = saved.decode("utf-8")
            self.assertEqual(re.findall(r"^【([^】]+)】", prompt, re.M),
                             ["参考图分工", "风格", "画面", "版面", "文字", "设计基线"])
            self.assertEqual(extract_prompt_text_lines(output), ["一张图解释采样", "【实测】42 Hz"])
            self.assertTrue(saved.endswith((SCRIPTS.parent / "references/design-baseline.txt").read_bytes()))
            payload["texts"][0][1] = "第一项｜第二项"
            page.write_text(json.dumps(payload), encoding="utf-8")
            rejected = subprocess.run(cmd, capture_output=True, encoding="utf-8")
            self.assertNotEqual(rejected.returncode, 0)
            self.assertIn("｜", rejected.stderr)
            self.assertEqual(output.read_bytes(), saved)


if __name__ == "__main__":
    unittest.main()
