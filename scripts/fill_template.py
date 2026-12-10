
"""替换现有网页演示的纯文本槽位，并输出单文件 HTML。"""

from argparse import ArgumentParser
from html import escape
from html.parser import HTMLParser
import json
from pathlib import Path
import re
from tempfile import NamedTemporaryFile

from build import offline_html


class TemplateSlots(HTMLParser):
    def __init__(self, source: str):
        super().__init__(convert_charrefs=False)
        self.source = source
        self.line_starts = [0]
        self.line_starts.extend(i + 1 for i, char in enumerate(source) if char == "\n")
        self.slots: dict[str, tuple[int, int]] = {}
        self.active: tuple[str, str, int] | None = None
        self.feed(source)
        self.close()
        if self.active:
            raise ValueError(f"槽位没有结束标签：{self.active[0]}")
        if not self.slots:
            raise ValueError("模板中没有 data-yf-slot 文本槽位。")

    def source_offset(self) -> int:
        line, column = self.getpos()
        return self.line_starts[line - 1] + column

    def handle_starttag(self, tag, attrs):
        if self.active:
            raise ValueError(f"槽位必须是纯文本元素：{self.active[0]}")
        keys = [value for name, value in attrs if name == "data-yf-slot"]
        if not keys:
            return
        if len(keys) != 1 or not keys[0] or keys[0].strip() != keys[0] or keys[0] in self.slots:
            raise ValueError(f"空槽位或重复槽位：{keys}")
        if tag in {"script", "style", "template", "noscript", "iframe", "input", "img", "br", "hr", "link", "meta", "source"}:
            raise ValueError(f"该元素不能作为文本槽位：{tag}")
        self.active = keys[0], tag, self.source_offset() + len(self.get_starttag_text())

    def handle_startendtag(self, tag, attrs):
        if self.active or any(name == "data-yf-slot" for name, _ in attrs):
            raise ValueError("槽位必须使用成对标签且只含文本。")

    def handle_endtag(self, tag):
        if not self.active:
            return
        key, opened, start = self.active
        if tag != opened:
            raise ValueError(f"槽位标签不匹配：{key}")
        self.slots[key] = start, self.source_offset()
        self.active = None

    def handle_comment(self, data):
        if self.active:
            raise ValueError(f"槽位内须保留纯文本：{self.active[0]}")

    def fill(self, values: dict[str, str]) -> str:
        expected = self.slots.keys()
        if expected != values.keys():
            raise ValueError(f"槽位不一致，缺少：{sorted(expected - values.keys())}，额外：{sorted(values.keys() - expected)}")
        chunks = []
        previous = 0
        for key, (start, end) in self.slots.items():
            chunks.extend((self.source[previous:start], escape(values[key], quote=False)))
            previous = end
        chunks.append(self.source[previous:])
        return "".join(chunks)


def unique_pairs(pairs):
    values = dict(pairs)
    if len(values) != len(pairs):
        raise ValueError("讲稿 JSON 包含重复键。")
    return values


def main(argv: list[str] | None = None) -> None:
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path, help="含 data-yf-slot 的 HTML 模板")
    parser.add_argument("content", type=Path, help="槽位名到文本的 JSON 对象")
    parser.add_argument("--out", type=Path, required=True, help="独立 HTML 输出路径")
    parser.add_argument("--root", type=Path, help="素材项目根目录，默认是模板所在目录")
    args = parser.parse_args(argv)
    try:
        template, content, out = (path.resolve() for path in (args.template, args.content, args.out))
        root = args.root.resolve() if args.root else template.parent
        if not template.is_relative_to(root):
            raise ValueError("模板必须位于素材项目根目录内。")
        if out in (template, content):
            raise ValueError("输出必须使用单独的文件路径。")
        values = json.loads(content.read_text(encoding="utf-8-sig"), object_pairs_hook=unique_pairs)
        if not isinstance(values, dict) or any(not isinstance(value, str) for value in values.values()):
            raise ValueError("讲稿必须是槽位名到纯文本字符串的 JSON 对象。")
        source = template.read_bytes().decode("utf-8")
        marker = "\ue000yf-slot\ue001"
        while marker in source:
            marker += "_"
        slots = TemplateSlots(source)
        tokens = {key: f"{marker}{i}{marker}" for i, key in enumerate(values)}
        bundled = offline_html(root, template, slots.fill(tokens))
        # 讲稿中的 url(...) 属于可见文字，素材扫描完成后再把它注入。
        escaped = [escape(value, quote=False) for value in values.values()]
        token_pattern = f"{re.escape(marker)}([0-9]+){re.escape(marker)}"
        rendered = re.sub(token_pattern, lambda match: escaped[int(match[1])], bundled)
        out.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=out.parent, delete=False) as stream:
            staged = Path(stream.name)
            try:
                stream.write(rendered.encode("utf-8"))
                stream.close()
                staged.replace(out)
            finally:
                stream.close()
                staged.unlink(missing_ok=True)
    except (OSError, ValueError, RuntimeError) as error:
        parser.exit(1, f"yf-PPT：{error}\n")
    print(out)


if __name__ == "__main__":
    main()
