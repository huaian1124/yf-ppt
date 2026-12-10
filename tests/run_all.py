"""yf-PPT 零依赖并发与按依赖路由测试调度器（无损提速，零删减断言）。

能力：
1. 自动探测主 Python 与可选 Playwright Runtime Python（--runtime-python 或环境变量 YF_PPT_RUNTIME_PY）；
2. 将 Playwright 浏览器测试精准路由到具备 Playwright 的解释器，其余全部测试路由至主解释器，彻底消除双环境重复执行；
3. 按测试文件多进程并发运行（含 Node 插件契约测试），保证独立 TemporaryDirectory 完全隔离，并输出精简耗时统计。
"""
from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time

REPO = Path(__file__).resolve().parents[1]
TESTS_DIR = REPO / "tests"
PLAYWRIGHT_TEST_FILES = {"test_verify_summary.py"}
PLAYWRIGHT_EXTRA_TARGETS = [
    ("test_build.BuildBrowserTests", "tests.test_build.BuildBrowserTests"),
]
# 将单个耗时 >5s 的独立黑盒测试按方法级切分并发，零修改原测试逻辑即可缩短关键路径
SPLIT_METHOD_TARGETS: dict[str, list[tuple[str, str]]] = {
    "test_morph.py": [
        ("test_morph.bg_align", "tests.test_morph.MorphTests.test_background_assets_are_aligned_and_outside_pixels_are_preserved"),
        ("test_morph.native_morph", "tests.test_morph.MorphTests.test_native_morph_preserves_hidden_page_text_and_relationships"),
    ],
}
RAN_RE = re.compile(r"Ran\s+(\d+)\s+tests?\s+in\s+([\d.]+)s")
SKIP_RE = re.compile(r"skipped=(\d+)")


def _probe_modules(py_exe: str, mods: tuple[str, ...]) -> set[str]:
    code = (
        "import importlib.util, json; "
        f"print(json.dumps([m for m in {list(mods)!r} if importlib.util.find_spec(m) is not None]))"
    )
    try:
        proc = subprocess.run(
            [py_exe, "-c", code], capture_output=True, encoding="utf-8", timeout=10,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            return set(json.loads(proc.stdout.strip()))
    except Exception:
        pass
    return set()


def _discover_runtime_python(explicit: str | None) -> str | None:
    if explicit:
        p = Path(explicit)
        return str(p) if p.is_file() else None
    env_p = os.environ.get("YF_PPT_RUNTIME_PY")
    if env_p and Path(env_p).is_file():
        return env_p
    # 自动侦测邻近项目的 .yf-ppt-runtime
    for base in (REPO, REPO.parent):
        for cand in (
            base / ".yf-ppt-runtime" / "Scripts" / "python.exe",
            base / ".yf-ppt-runtime" / "bin" / "python",
        ):
            if cand.is_file():
                return str(cand)
        for sub in sorted(base.glob("*/.yf-ppt-runtime/Scripts/python.exe")):
            if sub.is_file():
                return str(sub)
        for sub in sorted(base.glob("*/.yf-ppt-runtime/bin/python")):
            if sub.is_file():
                return str(sub)
    return None


def _run_job(label: str, cmd: list[str], cwd: Path) -> dict:
    t0 = time.perf_counter()
    proc = subprocess.run(cmd, cwd=str(cwd), capture_output=True, encoding="utf-8", errors="replace", timeout=180)
    dt = time.perf_counter() - t0
    combined = (proc.stderr or "") + "\n" + (proc.stdout or "")
    ran = 0
    skipped = 0
    m = RAN_RE.search(combined)
    if m:
        ran = int(m.group(1))
    ms = SKIP_RE.search(combined)
    if ms:
        skipped = int(ms.group(1))
    if label.endswith(".mjs"):
        m_pass = re.search(r"pass\s+(\d+)", combined)
        if m_pass:
            ran = int(m_pass.group(1))
    return {
        "label": label,
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "seconds": round(dt, 2),
        "ran": ran,
        "skipped": skipped,
        "output": combined.strip() if proc.returncode != 0 else "",
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--runtime-python", help="可选：安装了 Playwright 的 .yf-ppt-runtime Python 路径")
    parser.add_argument("--workers", type=int, default=min(8, max(2, (os.cpu_count() or 4))),
                        help="并发工作进程数（默认 min(8, CPU核心数)）")
    parser.add_argument("--serial", action="store_true", help="串行模式（用于测速对比）")
    parser.add_argument("--no-node", action="store_true", help="跳过 Node 插件契约测试")
    parser.add_argument("--json", dest="as_json", action="store_true", help="以紧凑 JSON 输出结果")
    args = parser.parse_args(argv)

    main_py = sys.executable
    main_mods = _probe_modules(main_py, ("playwright", "cv2", "scipy", "pymupdf"))
    rt_py = _discover_runtime_python(args.runtime_python)
    rt_mods = _probe_modules(rt_py, ("playwright",)) if rt_py and Path(rt_py).resolve() != Path(main_py).resolve() else set()
    pw_py = main_py if "playwright" in main_mods else (rt_py if "playwright" in rt_mods else None)

    jobs: list[tuple[str, list[str]]] = []
    for path in sorted(TESTS_DIR.glob("test_*.py")):
        if path.name in PLAYWRIGHT_TEST_FILES:
            if pw_py:
                jobs.append((path.stem, [pw_py, "-X", "utf8", "-B", "-m", "unittest", f"tests.{path.stem}"]))
            continue
        # 若主 Python 缺 Playwright 而独立 runtime 具备 Playwright，将 test_build 拆分为核心测(主Py) + 浏览器测(PW Py)
        if path.name == "test_build.py" and pw_py and pw_py != main_py:
            jobs.append(("test_build.BuildTests", [main_py, "-X", "utf8", "-B", "-m", "unittest", "tests.test_build.BuildTests"]))
            for lbl, target in PLAYWRIGHT_EXTRA_TARGETS:
                jobs.append((lbl, [pw_py, "-X", "utf8", "-B", "-m", "unittest", target]))
        elif path.name in SPLIT_METHOD_TARGETS and not args.serial:
            for lbl, target in SPLIT_METHOD_TARGETS[path.name]:
                jobs.append((lbl, [main_py, "-X", "utf8", "-B", "-m", "unittest", target]))
        else:
            jobs.append((path.stem, [main_py, "-X", "utf8", "-B", "-m", "unittest", f"tests.{path.stem}"]))

    node_exe = shutil.which("node")
    node_test = TESTS_DIR / "dsh_plugin.test.mjs"
    if not args.no_node and node_exe and node_test.is_file():
        jobs.append(("dsh_plugin.test.mjs", [node_exe, "--test", str(node_test)]))

    # LPT（最长作业优先）排序：重型浏览器与图像处理任务先入池，消除多核末尾长尾等待
    heavy_priority = {
        "test_verify_summary": 0, "test_morph.native_morph": 1, "test_morph.bg_align": 2,
        "test_build.BuildBrowserTests": 3, "test_v116_motion_kit": 4, "test_group_report": 5,
        "test_native_motion": 6, "test_cinematic": 7, "test_high_motion": 8,
    }
    if not args.serial:
        jobs.sort(key=lambda item: (heavy_priority.get(item[0], 50), item[0]))

    t_start = time.perf_counter()
    results: list[dict] = []
    max_workers = 1 if args.serial else max(1, min(args.workers, len(jobs)))
    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futs = {pool.submit(_run_job, lbl, cmd, REPO): lbl for lbl, cmd in jobs}
        for fut in as_completed(futs):
            results.append(fut.result())
    wall = round(time.perf_counter() - t_start, 2)

    results.sort(key=lambda r: -r["seconds"])
    failed = [r for r in results if not r["ok"]]
    summary = {
        "ok": not failed,
        "wall_seconds": wall,
        "workers": max_workers,
        "jobs": len(results),
        "total_tests": sum(r["ran"] for r in results),
        "total_skipped": sum(r["skipped"] for r in results),
        "playwright_routed": pw_py is not None,
        "slowest": [{"label": r["label"], "s": r["seconds"], "ran": r["ran"]} for r in results[:8]],
        "failures": [{"label": r["label"], "rc": r["returncode"], "output": r["output"][-800:]} for r in failed],
    }
    if args.as_json:
        print(json.dumps(summary, ensure_ascii=False))
    else:
        status = "PASS" if summary["ok"] else "FAIL"
        print(f"[yf-ppt tests] {status} | {summary['total_tests']} tests ({summary['total_skipped']} skipped) | "
              f"{summary['jobs']} jobs x {max_workers}w | wall={wall:.2f}s | playwright={'ON' if pw_py else 'OFF'}")
        for r in results[:8]:
            mark = "OK" if r["ok"] else "FAIL"
            print(f"  {r['seconds']:5.2f}s  [{mark:4s}] {r['label']} ({r['ran']} tests)")
        for f in failed:
            print(f"\n--- FAILED: {f['label']} (rc={f['returncode']}) ---\n{f['output']}\n")
    return 0 if summary["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
