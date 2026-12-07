"""把演示稿的共享风格和单页变量编译为标准的六段生图提示词。"""

from argparse import ArgumentParser
import json
from pathlib import Path
from tempfile import NamedTemporaryFile


BASELINE = Path(__file__).resolve().parents[1] / "references/design-baseline.txt"


def read_object(path: Path) -> dict:
    value = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(value, dict):
        raise ValueError(f"{path.name} 需要是 JSON 对象。")
    return value


def text_field(data: dict, field: str, default: str | None = None) -> str:
    value = data.get(field, default)
    if not isinstance(value, str) or (default is None and not value.strip()):
        raise ValueError(f"{field} 需要有效文本。")
    return value.strip()


def compile_prompt(style: dict, page: dict) -> bytes:
    roles = text_field(page, "ref_roles", text_field(style, "ref_roles", "本页无参考图。"))
    dna = text_field(style, "style_dna")
    shot = text_field(page, "shot", "")
    scene = text_field(page, "scene")
    layout = text_field(page, "layout")
    texts = page.get("texts")
    if not isinstance(texts, list):
        raise ValueError("texts 需要 [标签, 逐字稿] 组成的数组。")
    lines = []
    for entry in texts:
        if (not isinstance(entry, list) or len(entry) != 2
                or any(not isinstance(item, str) or not item.strip() or item.splitlines() != [item]
                       for item in entry)
                or any(char in entry[0] for char in "[]")):
            raise ValueError("每个文字项需要单行标签和单行逐字稿。")
        label, value = entry
        if "｜" in label or "｜" in value:
            raise ValueError("逐字清单中的全角竖线 ｜ 请拆成独立文字项。")
        lines.append(f"[{label}] {value}")
    scene = f"{shot}。{scene}" if shot else scene
    sections = [
        f"【参考图分工】{roles}", f"【风格】{dna}", f"【画面】{scene}", f"【版面】{layout}",
        "\n".join(["【文字】逐字渲染，每条只出现一次，不要多余文字：", *lines]),
        "【设计基线】\n",
    ]
    return "\n\n".join(sections).encode("utf-8") + BASELINE.read_bytes()


def main() -> None:
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("style", type=Path)
    parser.add_argument("page", type=Path, help="单页 JSON，例如 prompts/s1.json")
    parser.add_argument("--out", type=Path, help="默认与单页 JSON 同名，后缀为 .txt")
    args = parser.parse_args()
    target = args.out or args.page.with_suffix(".txt")
    staged = None
    try:
        if target.resolve() in {args.style.resolve(), args.page.resolve()}:
            raise ValueError("输出必须使用单独的文件路径。")
        prompt = compile_prompt(read_object(args.style), read_object(args.page))
        target.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=target.parent, delete=False) as stream:
            staged = Path(stream.name)
            stream.write(prompt)
        staged.replace(target)
    except (OSError, ValueError) as error:
        parser.exit(1, f"yf-PPT：{error}\n")
    finally:
        if staged is not None:
            staged.unlink(missing_ok=True)
    print(target)


if __name__ == "__main__":
    main()
