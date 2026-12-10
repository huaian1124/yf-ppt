"""轻量进程内 CLI 调度器：免除重复 Python 冷启动开销，同时完整保留 argparse/stdout/stderr/退出码语义。"""
from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
import importlib.util
import io
from pathlib import Path
from types import ModuleType, SimpleNamespace
from typing import Callable

_MOD_CACHE: dict[str, ModuleType] = {}


def load_script_module(script_path: Path, cache_key: str | None = None) -> ModuleType:
    """按精确文件路径加载脚本模块（避免不同目录下同名 build.py 互相覆盖）。"""
    import sys

    key = cache_key or str(script_path.resolve())
    if key in _MOD_CACHE:
        return _MOD_CACHE[key]
    parent_str = str(script_path.resolve().parent)
    if parent_str not in sys.path:
        sys.path.insert(0, parent_str)
    spec = importlib.util.spec_from_file_location(f"_yf_inproc_{abs(hash(key))}", script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"无法加载脚本模块：{script_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _MOD_CACHE[key] = mod
    return mod


def call_main(main_fn: Callable[[list[str]], object], argv: list[str]) -> SimpleNamespace:
    """进程内调用 main(argv)，返回与 subprocess.CompletedProcess 字段一致的结果对象。"""
    out, err = io.StringIO(), io.StringIO()
    code = 0
    with redirect_stdout(out), redirect_stderr(err):
        try:
            ret = main_fn(argv)
            if isinstance(ret, int):
                code = ret
        except SystemExit as exc:
            if exc.code is None:
                code = 0
            elif isinstance(exc.code, int):
                code = exc.code
            else:
                err.write(str(exc.code))
                code = 1
    return SimpleNamespace(returncode=code, stdout=out.getvalue(), stderr=err.getvalue())
