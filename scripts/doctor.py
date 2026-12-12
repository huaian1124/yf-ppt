from __future__ import annotations

import argparse
import json
import shutil
import sys
from importlib import import_module
from pathlib import Path

ENGINE = Path(__file__).resolve().parents[1] / "engine" / "scripts"
sys.path.insert(0, str(ENGINE))


def check_environment(*, html_only: bool = False) -> dict:
    python_ok = sys.version_info >= (3, 10)
    if html_only:
        return {
            "python": sys.version.split()[0], "python_path": sys.executable,
            "missing_packages": [], "chromium_version": None, "chromium_error": "",
            "html_export": python_ok, "pptx_export": False, "html_visual_check": False,
            "pptx_renderer": None, "skipped": ["pptx", "chromium", "renderer"],
        }

    packages = (("pillow", "PIL.Image"), ("python-pptx", "pptx"), ("playwright", "playwright.sync_api"))
    missing = []
    for label, module in packages:
        try:
            import_module(module)
        except (ImportError, OSError):
            missing.append(label)

    pillow = None if "pillow" in missing else import_module("PIL").__version__
    browser_version = None
    browser_error = ""
    if "playwright" not in missing:
        from playwright.sync_api import Error, sync_playwright
        from _runtime_utils import launch_chromium

        try:
            with sync_playwright() as playwright:
                browser = launch_chromium(playwright, args=["--disable-dev-shm-usage"])
                browser_version = browser.version
                browser.close()
        except (Error, OSError, RuntimeError) as exc:
            browser_error = str(exc).split("\n", 1)[0]

    renderer = None
    if "pillow" not in missing and shutil.which("pdftoppm"):
        from verify_deck import find_soffice

        if find_soffice():
            renderer = "LibreOffice + pdftoppm"
        elif sys.platform == "darwin" and Path("/Applications/Keynote.app").exists():
            renderer = "Keynote + pdftoppm"

    return {
        "python": sys.version.split()[0], "python_path": sys.executable,
        "pillow_version": pillow, "missing_packages": missing, "chromium_version": browser_version, "chromium_error": browser_error,
        "html_export": python_ok, "pptx_export": python_ok and not missing and bool(browser_version),
        "html_visual_check": python_ok and "pillow" not in missing and bool(browser_version),
        "pptx_renderer": renderer,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="检查当前 Python 和浏览器能完成哪些 yf-PPT 任务。")
    parser.add_argument("--html-only", action="store_true", help="只检查能否构建单文件网页")
    parser.add_argument("--json", action="store_true", help="输出供工作台读取的 JSON")
    args = parser.parse_args()
    result = check_environment(html_only=args.html_only)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, separators=(",", ":")))
    else:
        print(f"Python {result['python']} · {result['python_path']}")
        print(f"离线 HTML {'可构建' if result['html_export'] else '需要 Python 3.10 或更高版本'}")
    if not args.json and not args.html_only:
        if result["pillow_version"]:
            print(f"Pillow {result['pillow_version']}")
            if int(result["pillow_version"].split(".")[0]) < 13:
                print("处理外部图片前，建议使用 Python 3.11 或更新版本并在项目环境安装 Pillow 13。")
        print(f"可编辑 PPTX {'可导出' if result['pptx_export'] else '当前环境缺少依赖'}")
        print(f"Chromium {result['chromium_version'] or '未成功启动'}")
        print(f"PPTX 渲染 {result['pptx_renderer'] or '未检测到可用的渲染和转图工具'}")
        if result["missing_packages"]:
            print("请在当前 Python 环境安装 " + "、".join(result["missing_packages"]))
        if not result["chromium_version"] and "playwright" not in result["missing_packages"]:
            print("可执行 python -m playwright install chromium，或检查本机 Chrome / Edge。")
        if result["chromium_error"]:
            print(result["chromium_error"])
    return 0 if result["html_export" if args.html_only else "pptx_export"] else 1


if __name__ == "__main__":
    sys.exit(main())
