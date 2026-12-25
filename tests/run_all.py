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
import threading
import time

REPO = Path(__file__).resolve().parents[1]
TESTS_DIR = REPO / "tests"
PLAYWRIGHT_TEST_FILES = {
    "test_verify_summary.py",
    "test_v2150_bg_browser.py",
    "test_v2200_browser_e2e.py",
    "test_v400_architecture_and_annotations.py",
    "test_v410_style_preview_framing_stage.py",
    "test_v420_pdf_ingest_swiss_placeholders.py",
    "test_v430_edits_data_charts_recipes.py",
}
PLAYWRIGHT_EXTRA_TARGETS = [
    ("test_build.BuildBrowserTests", "tests.test_build.BuildBrowserTests"),
]
RAN_RE = re.compile(r"Ran\s+(\d+)\s+tests?\s+in\s+([\d.]+)s")
SKIP_RE = re.compile(r"skipped=(\d+)")
NODE_TESTS_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?tests\s+(\d+)\s*$")
NODE_PASS_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?pass\s+(\d+)\s*$")
NODE_FAIL_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?fail\s+(\d+)\s*$")
NODE_SKIP_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?skipped\s+(\d+)\s*$")
NODE_CANCEL_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?cancelled\s+(\d+)\s*$")
NODE_TODO_RE = re.compile(r"(?m)^\s*(?:#\s*|ℹ\s*)?todo\s+(\d+)\s*$")
# 发布前门禁必需存在并实际执行的核心测试组，防止空目录或漏打包测试集时返回 PASS
REQUIRED_TEST_GROUPS: tuple[str, ...] = (
    "test_build", "test_cinematic", "test_compile_prompt", "test_fill_template",
    "test_first_draft", "test_group_report", "test_high_motion", "test_inspect_pptx", "test_morph",
    "test_native_motion", "test_setup_runtime", "test_shared_media", "test_v116_motion_kit",
    "test_v200_organic_motion", "test_v2100_review_fixes", "test_v210_typography_aesthetics",
    "test_v2110_review_fixes", "test_v2120_optimization", "test_v2130_editorial",
    "test_v2140_delivery", "test_v2150_bg_browser", "test_v2150_design_audit",
    "test_v2160_editorial_aesthetics", "test_v2200_browser_e2e", "test_v2200_layouts_diagrams_vector",
    "test_v220_aesthetic_fusion", "test_v230_anti_ai_guardrails",
    "test_v240_2k_antislop_and_palette", "test_v250_apple_and_essay_finale",
    "test_v250_theater_and_archetypes", "test_v260_smart_finale", "test_v270_release_integrity",
    "test_v280_review_fixes", "test_v290_review_fixes", "test_v300_wave1_foundation",
    "test_v300_wave2_visual_content", "test_v300_wave3_stage_verify", "test_v310_chinese_aesthetics",
    "test_v320_recipes_and_fast_gate", "test_v330_templates_redesign_charts",
    "test_v400_architecture_and_annotations", "test_v410_style_preview_framing_stage",
    "test_v420_pdf_ingest_swiss_placeholders", "test_v430_edits_data_charts_recipes",
    "test_v440_playback_probe_and_verify_split",
    "test_v450_auto_repair_and_h2p_split",
    "test_v460_kinetic_ui_and_procedural_art",
    "test_v470_sankey_radar_brand_audit_probe",
    "test_v480_data_deck_brand_repair_and_pw_pool",
    "test_v490_fortune500_bento_and_competition_visuals",
    "test_v410_ink_blend_and_morph_fade_rhythm",
    "test_v411_depth_sandwich_and_bychar_morph",
    "test_v412_lens_zoom_and_director_engine",
    "test_verify_summary",
    "dsh_plugin.test.mjs",
)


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


def _parse_runner_counts(label: str, combined: str) -> tuple[int, int, bool]:
    """按运行器分别解析测试总数、跳过/取消/待办数与解析状态（防止 Node 跳过项漏报）。"""
    if label.endswith(".mjs"):
        m_tests = NODE_TESTS_RE.search(combined)
        m_pass = NODE_PASS_RE.search(combined)
        m_fail = NODE_FAIL_RE.search(combined)
        m_skip = NODE_SKIP_RE.search(combined)
        m_cancel = NODE_CANCEL_RE.search(combined)
        m_todo = NODE_TODO_RE.search(combined)
        if not (m_tests or m_pass):
            return 0, 0, False
        n_pass = int(m_pass.group(1)) if m_pass else 0
        n_fail = int(m_fail.group(1)) if m_fail else 0
        n_skip = int(m_skip.group(1)) if m_skip else 0
        n_cancel = int(m_cancel.group(1)) if m_cancel else 0
        n_todo = int(m_todo.group(1)) if m_todo else 0
        ran = int(m_tests.group(1)) if m_tests else (n_pass + n_fail + n_skip + n_cancel + n_todo)
        skipped = n_skip + n_cancel + n_todo
        return ran, skipped, True

    m = RAN_RE.search(combined)
    if not m:
        return 0, 0, False
    ran = int(m.group(1))
    ms = SKIP_RE.search(combined)
    skipped = int(ms.group(1)) if ms else 0
    return ran, skipped, True


def _run_job(label: str, cmd: list[str], cwd: Path, sem: threading.Semaphore | None = None) -> dict:
    if sem is not None:
        sem.acquire()
    t0 = time.perf_counter()
    try:
        proc = subprocess.run(cmd, cwd=str(cwd), capture_output=True, encoding="utf-8", errors="replace", timeout=180)
    except subprocess.TimeoutExpired as exc:
        dt = time.perf_counter() - t0
        out = exc.output.decode("utf-8", "replace") if isinstance(exc.output, bytes) else (exc.output or "")
        err = exc.stderr.decode("utf-8", "replace") if isinstance(exc.stderr, bytes) else (exc.stderr or "")
        detail = (err + "\n" + out).strip()
        msg = f"子进程超时（>{exc.timeout}s）" + (f"\n{detail}" if detail else "")
        return {
            "label": label,
            "ok": False,
            "returncode": 124,
            "seconds": round(dt, 2),
            "ran": 0,
            "parsed_count": False,
            "skipped": 0,
            "output": msg,
        }
    finally:
        if sem is not None:
            sem.release()
    dt = time.perf_counter() - t0
    combined = (proc.stderr or "") + "\n" + (proc.stdout or "")
    ran, skipped, parsed_count = _parse_runner_counts(label, combined)
    return {
        "label": label,
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "seconds": round(dt, 2),
        "ran": ran,
        "parsed_count": parsed_count,
        "skipped": skipped,
        "output": combined.strip() if proc.returncode != 0 else "",
    }


def _probe_binary(env_var: str, binary: str) -> str | None:
    env_val = os.environ.get(env_var)
    if env_val and Path(env_val).is_file():
        return env_val
    return shutil.which(binary)


def _discover_changed_files(repo: Path) -> list[str]:
    """探测工作区相对 HEAD 的改动与未跟踪路径（用于 --changed 增量单测路由）。"""
    git_bin = shutil.which("git")
    if not git_bin:
        for cand in (
            Path.home() / "AppData/Local/GitHubDesktop/app-3.6.6/resources/app/git/cmd/git.exe",
            Path("C:/Program Files/Git/cmd/git.exe"),
        ):
            if cand.is_file():
                git_bin = str(cand)
                break
    if not git_bin:
        return []
    try:
        proc = subprocess.run(
            [git_bin, "-C", str(repo), "status", "--porcelain"],
            capture_output=True, encoding="utf-8", errors="replace", timeout=8,
        )
        if proc.returncode != 0:
            return []
        files: list[str] = []
        for raw in proc.stdout.splitlines():
            line = raw.rstrip()
            if len(line) < 4:
                continue
            path_part = line[3:].strip()
            if " -> " in path_part:
                path_part = path_part.split(" -> ", 1)[1].strip()
            files.append(path_part.strip('"').replace("\\", "/"))
        return files
    except Exception:
        return []


def _select_changed_test_stems(changed_files: list[str], all_stems: set[str]) -> set[str]:
    """按改动路径映射到高相关单测组，确保日常开发 < 2s 极速反馈。"""
    if not changed_files:
        return set()
    selected: set[str] = set()
    for rel in changed_files:
        p = Path(rel)
        if p.parts and p.parts[0] == "tests":
            if p.name == "dsh_plugin.test.mjs":
                selected.add("dsh_plugin.test.mjs")
            elif p.suffix == ".py" and p.stem in all_stems:
                selected.add(p.stem)
            continue
        stem = p.stem
        if rel in ("SKILL.md", "package.json", "dsh-plugin.mjs") or rel.startswith("references/"):
            selected.update({"dsh_plugin.test.mjs", "test_v2120_optimization", "test_v300_wave1_foundation"})
        if "verify_first_draft" in stem:
            selected.update({"test_first_draft", "test_v270_release_integrity", "test_v310_chinese_aesthetics"})
        if "aesthetic_audit" in stem or "pixel_contrast" in stem:
            selected.update({"test_v2130_editorial", "test_v310_chinese_aesthetics", "test_v320_recipes_and_fast_gate"})
        if "scene_recipes" in stem or "_recipes_extended" in stem:
            selected.update({"test_v320_recipes_and_fast_gate", "test_v430_edits_data_charts_recipes"})
        if "apply_text_edits" in stem or "data_to_chart" in stem or "_adv_charts_v43" in stem:
            selected.add("test_v430_edits_data_charts_recipes")
        if "palette" in stem or "extract_palette" in stem or "ooxml_theme" in stem:
            selected.update({"test_v240_2k_antislop_and_palette", "test_v300_wave1_foundation", "test_v310_chinese_aesthetics"})
        if "deck_rhythm" in stem or "typography" in stem:
            selected.update({"test_v300_wave1_foundation", "test_v310_chinese_aesthetics"})
        if "visual_framing" in stem or "advanced_charts" in stem or "native_diagrams" in stem or "native_math_code" in stem:
            selected.update({"test_v300_wave2_visual_content", "test_v310_chinese_aesthetics"})
        if "deck_shell" in stem or "html_to_pptx" in stem or "extract_slide_dom" in stem or stem in ("_slide_motion_emit", "_manifest_audit"):
            selected.update({"test_build", "test_v300_wave3_stage_verify", "test_v310_chinese_aesthetics", "test_v450_auto_repair_and_h2p_split"})
        if "build" == stem:
            selected.update({"test_build", "test_v270_release_integrity", "test_v320_recipes_and_fast_gate", "test_v450_auto_repair_and_h2p_split"})
        if "auto_repair" in stem:
            selected.add("test_v450_auto_repair_and_h2p_split")
        if "procedural_art" in stem or stem in ("deck_shell", "palette", "_recipes_extended"):
            selected.add("test_v460_kinetic_ui_and_procedural_art")
        if "_adv_charts_v47" in stem or "brand_audit" in stem or "playback_probe" in stem or "data_to_chart" in stem or "advanced_charts" in stem:
            selected.add("test_v470_sankey_radar_brand_audit_probe")
        if "data_deck" in stem or "auto_repair" in stem or "brand_audit" in stem or "scene_recipes" in stem or "run_all" in stem:
            selected.add("test_v480_data_deck_brand_repair_and_pw_pool")
        if "ink_blend" in stem or "_recipes_v410" in stem or "_motion_rules" in stem or "_slide_motion_emit" in stem or "scene_recipes" in stem:
            selected.add("test_v410_ink_blend_and_morph_fade_rhythm")
        if "ink_blend" in stem or "_recipes_v411" in stem or "_motion_rules" in stem or "_slide_motion_emit" in stem or "deck_shell" in stem or "scene_recipes" in stem:
            selected.add("test_v411_depth_sandwich_and_bychar_morph")
        if "director_engine" in stem or "extract_slide_dom" in stem or "html_to_pptx" in stem or "build" == stem or "_recipes_v411" in stem:
            selected.add("test_v412_lens_zoom_and_director_engine")
        if "verify_deck" in stem or stem.startswith("_verify_"):
            selected.update({"test_v2150_bg_browser", "test_verify_summary", "test_v300_wave3_stage_verify", "test_v440_playback_probe_and_verify_split"})
        if "playback_probe" in stem:
            selected.add("test_v440_playback_probe_and_verify_split")
        if "morph" in rel:
            selected.add("test_morph")
        if "cinematic" in rel:
            selected.add("test_cinematic")
        if "run_all" in stem:
            selected.update({"test_v270_release_integrity", "test_v320_recipes_and_fast_gate"})
        # 兜底：若存在同名 test_<stem> 则自动纳入
        cand = f"test_{stem}"
        if cand in all_stems:
            selected.add(cand)
    return {s for s in selected if s in all_stems or s == "dsh_plugin.test.mjs"}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--runtime-python", help="可选：安装了 Playwright 的 .yf-ppt-runtime Python 路径")
    parser.add_argument("--workers", type=int, default=min(16, max(2, (os.cpu_count() or 4))),
                        help="并发工作进程数（默认 min(16, CPU核心数)）")
    parser.add_argument("--pw-workers", type=int, default=4,
                        help="Playwright 无头浏览器测试最大并发数（默认 4，避免多 Chromium 冷启争抢拉长墙钟）")
    parser.add_argument("--serial", action="store_true", help="串行模式（用于测速对比）")
    parser.add_argument("--no-node", action="store_true", help="跳过 Node 插件契约测试")
    parser.add_argument("--fast", action="store_true",
                        help="开发极速模式：跳过重型 Playwright 浏览器单测，仅跑纯逻辑与 OOXML 回归（通常 < 2.5s）")
    parser.add_argument("--changed", action="store_true",
                        help="增量模式：按 git 工作区改动自动只跑关联单测组（无改动时自动回退 --fast）")
    parser.add_argument("--release-gate", "--strict", dest="release_gate", action="store_true",
                        help="发布前强门禁：要求零缺失依赖、零未调度作业、零跳过且全部测试通过")
    parser.add_argument("--json", dest="as_json", action="store_true", help="以紧凑 JSON 输出结果")
    args = parser.parse_args(argv)
    if args.release_gate and (args.fast or args.changed):
        parser.error("--release-gate 必须执行全量测试，不可与 --fast 或 --changed 同时使用。")

    main_py = sys.executable
    main_mods = _probe_modules(main_py, ("playwright", "cv2", "scipy", "pymupdf"))
    rt_py = None if "playwright" in main_mods else _discover_runtime_python(args.runtime_python)
    rt_mods = _probe_modules(rt_py, ("playwright",)) if rt_py and Path(rt_py).resolve() != Path(main_py).resolve() else set()
    pw_py = main_py if "playwright" in main_mods else (rt_py if "playwright" in rt_mods else None)
    ffmpeg_exe = _probe_binary("YF_PPT_FFMPEG", "ffmpeg")
    ffprobe_exe = _probe_binary("YF_PPT_FFPROBE", "ffprobe")
    node_exe = shutil.which("node")

    missing_dependencies: list[str] = []
    if pw_py is None:
        missing_dependencies.append("playwright")
    if ffmpeg_exe is None:
        missing_dependencies.append("ffmpeg")
    if ffprobe_exe is None:
        missing_dependencies.append("ffprobe")
    if not args.no_node and node_exe is None:
        missing_dependencies.append("node")
    for mod in ("cv2", "scipy", "pymupdf"):
        if mod not in main_mods:
            missing_dependencies.append(mod)

    all_py_tests = sorted(TESTS_DIR.glob("test_*.py"))
    all_stems = {p.stem for p in all_py_tests}
    selected_stems: set[str] | None = None
    mode_tag = " [RELEASE-GATE]" if args.release_gate else ""
    if args.changed:
        changed_files = _discover_changed_files(REPO)
        selected_stems = _select_changed_test_stems(changed_files, all_stems)
        if selected_stems:
            mode_tag = " [CHANGED]"
        else:
            args.fast = True
            selected_stems = None
    if args.fast and not mode_tag:
        mode_tag = " [FAST]"

    jobs: list[tuple[str, list[str]]] = []
    omitted_jobs: list[dict[str, str]] = []
    for path in all_py_tests:
        if selected_stems is not None and path.stem not in selected_stems:
            continue
        if path.name in PLAYWRIGHT_TEST_FILES:
            if args.fast:
                omitted_jobs.append({"label": path.stem, "reason": "skipped via --fast"})
                continue
            if pw_py:
                jobs.append((path.stem, [pw_py, "-X", "utf8", "-B", "-m", "unittest", f"tests.{path.stem}"]))
            else:
                omitted_jobs.append({"label": path.stem, "reason": "missing playwright"})
            continue
        # 若主 Python 缺 Playwright 而独立 runtime 具备 Playwright，将 test_build 拆分为核心测(主Py) + 浏览器测(PW Py)
        if path.name == "test_build.py" and (args.fast or (pw_py and pw_py != main_py)):
            jobs.append(("test_build.BuildTests", [main_py, "-X", "utf8", "-B", "-m", "unittest", "tests.test_build.BuildTests"]))
            if args.fast:
                for lbl, _ in PLAYWRIGHT_EXTRA_TARGETS:
                    omitted_jobs.append({"label": lbl, "reason": "skipped via --fast"})
            else:
                for lbl, target in PLAYWRIGHT_EXTRA_TARGETS:
                    jobs.append((lbl, [pw_py, "-X", "utf8", "-B", "-m", "unittest", target]))
        else:
            jobs.append((path.stem, [main_py, "-X", "utf8", "-B", "-m", "unittest", f"tests.{path.stem}"]))

    node_test = TESTS_DIR / "dsh_plugin.test.mjs"
    if node_test.is_file() and (selected_stems is None or "dsh_plugin.test.mjs" in selected_stems):
        if args.no_node:
            omitted_jobs.append({"label": "dsh_plugin.test.mjs", "reason": "disabled via --no-node"})
        elif node_exe:
            jobs.append(("dsh_plugin.test.mjs", [node_exe, "--test", str(node_test)]))
        else:
            omitted_jobs.append({"label": "dsh_plugin.test.mjs", "reason": "missing node"})

    # LPT（最长作业优先）排序：重型浏览器与图像处理任务先入池，消除多核末尾长尾等待
    heavy_priority = {
        "test_v420_pdf_ingest_swiss_placeholders": 0,
        "test_v300_wave3_stage_verify": 0,
        "test_v430_edits_data_charts_recipes": 0,
        "test_v2150_bg_browser": 1,
        "test_build": 1, "test_build.BuildBrowserTests": 1,
        "test_v410_style_preview_framing_stage": 1,
        "test_v400_architecture_and_annotations": 2,
        "test_v2100_review_fixes": 2, "test_cinematic": 2,
        "test_v2200_browser_e2e": 4, "test_verify_summary": 4,
        "test_morph": 5, "test_v2130_editorial": 6, "test_v280_review_fixes": 7,
        "test_v116_motion_kit": 8, "test_group_report": 9,
        "test_native_motion": 10, "test_high_motion": 11,
    }
    if not args.serial:
        jobs.sort(key=lambda item: (heavy_priority.get(item[0], 50), item[0]))

    t_start = time.perf_counter()
    results: list[dict] = []
    max_workers = 1 if args.serial else max(1, min(args.workers, len(jobs)))
    pw_stems = {Path(name).stem for name in PLAYWRIGHT_TEST_FILES} | {lbl for lbl, _ in PLAYWRIGHT_EXTRA_TARGETS}
    pw_limit = max(1, min(max_workers, int(args.pw_workers)))
    pw_sem = threading.Semaphore(pw_limit) if (not args.serial and pw_limit < max_workers) else None
    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futs = {
            pool.submit(_run_job, lbl, cmd, REPO, pw_sem if lbl in pw_stems else None): lbl
            for lbl, cmd in jobs
        }
        for fut in as_completed(futs):
            results.append(fut.result())
    wall = round(time.perf_counter() - t_start, 2)

    results.sort(key=lambda r: -r["seconds"])
    failed = [r for r in results if not r["ok"]]
    skipped_jobs = [{"label": r["label"], "skipped": r["skipped"]} for r in results if r["skipped"] > 0]
    total_tests = sum(r["ran"] for r in results)
    total_skipped = sum(r["skipped"] for r in results)
    executed_labels = {r["label"] for r in results}
    unparsed_jobs = [r["label"] for r in results if (not r.get("parsed_count")) or r["ran"] <= 0]

    missing_required_groups: list[str] = []
    for req in REQUIRED_TEST_GROUPS:
        if req == "test_build":
            has_req = ("test_build" in executed_labels) or (
                "test_build.BuildTests" in executed_labels and "test_build.BuildBrowserTests" in executed_labels
            )
        else:
            has_req = req in executed_labels
        if not has_req:
            missing_required_groups.append(req)

    gate_violations: list[str] = []
    if len(results) == 0:
        gate_violations.append("未调度任何测试作业（jobs=0）")
    if total_tests == 0:
        gate_violations.append("实际执行测试总数为 0（total_tests=0）")
    if missing_required_groups:
        gate_violations.append("缺少必需测试组: " + ", ".join(missing_required_groups))
    if unparsed_jobs:
        gate_violations.append("测试计数解析失败或执行 0 用例: " + ", ".join(unparsed_jobs))
    if missing_dependencies:
        gate_violations.append("缺失必需依赖: " + ", ".join(missing_dependencies))
    if omitted_jobs:
        gate_violations.append("存在未调度作业: " + ", ".join(f"{o['label']}({o['reason']})" for o in omitted_jobs))
    if total_skipped > 0:
        gate_violations.append(
            "存在跳过测试: " + ", ".join(f"{s['label']}={s['skipped']}" for s in skipped_jobs)
        )
    release_gate_passed = (not failed) and (not gate_violations)
    overall_ok = release_gate_passed if args.release_gate else (not failed)

    summary = {
        "ok": overall_ok,
        "release_gate": args.release_gate,
        "release_gate_passed": release_gate_passed,
        "gate_violations": gate_violations,
        "wall_seconds": wall,
        "workers": max_workers,
        "jobs": len(results),
        "total_tests": total_tests,
        "total_skipped": total_skipped,
        "playwright_routed": pw_py is not None,
        "missing_dependencies": missing_dependencies,
        "missing_required_groups": missing_required_groups,
        "unparsed_jobs": unparsed_jobs,
        "omitted_jobs": omitted_jobs,
        "skipped_jobs": skipped_jobs,
        "slowest": [{"label": r["label"], "s": r["seconds"], "ran": r["ran"]} for r in results[:8]],
        "failures": [{"label": r["label"], "rc": r["returncode"], "output": r["output"][-800:]} for r in failed],
    }
    if args.as_json:
        print(json.dumps(summary, ensure_ascii=False))
    else:
        status = "PASS" if overall_ok else "FAIL"
        gate_tag = mode_tag
        print(
            f"[yf-ppt tests{gate_tag}] {status} | {summary['total_tests']} tests ({total_skipped} skipped) | "
            f"{summary['jobs']} jobs x {max_workers}w | wall={wall:.2f}s | playwright={'ON' if pw_py else 'OFF'}"
        )
        if missing_dependencies or omitted_jobs or skipped_jobs:
            print(
                f"  [WARN] missing_deps={missing_dependencies} | "
                f"omitted={[o['label'] for o in omitted_jobs]} | "
                f"skipped={[(s['label'], s['skipped']) for s in skipped_jobs]}"
            )
        for r in results[:8]:
            mark = "OK" if r["ok"] else "FAIL"
            print(f"  {r['seconds']:5.2f}s  [{mark:4s}] {r['label']} ({r['ran']} tests)")
        for f in failed:
            print(f"\n--- FAILED: {f['label']} (rc={f['returncode']}) ---\n{f['output']}\n")
        if args.release_gate and gate_violations:
            print("\n--- RELEASE GATE BLOCKED ---\n" + "\n".join(gate_violations) + "\n")
    return 0 if overall_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
