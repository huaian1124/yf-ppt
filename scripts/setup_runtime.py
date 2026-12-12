from __future__ import annotations

import argparse
import os
from hashlib import sha256
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import NamedTemporaryFile, TemporaryDirectory
from urllib.request import urlopen
import venv
from zipfile import BadZipFile, ZipFile


NATIVE_VERSION = "6.7.2"
NATIVE_URL = f"https://github.com/hugohe3/ppt-master/releases/download/v{NATIVE_VERSION}/ppt-master-skill-v{NATIVE_VERSION}.zip"
NATIVE_SHA256 = "b93c5ef3a52ae1f0d1412aa9b85aae6706b769ed3e8cf5b1682dec1cbbf2860f"
# 让目标虚拟环境按自己的 Python 版本选包，兼容既有的 3.10 项目。
INSPECT_PACKAGES = (
    "python-pptx>=1.0,<2",
    "Pillow>=13,<14; python_version >= '3.11'",
    "Pillow>=10,<13; python_version < '3.11'",
)
MORPH_PACKAGES = (*INSPECT_PACKAGES, "numpy>=1.26,<3")
CINEMATIC_PACKAGES = (*MORPH_PACKAGES, "scipy>=1.11,<2", "opencv-python-headless>=4.8,<5", "PyMuPDF>=1.24.4,<2")
BUILD_PACKAGES = (*INSPECT_PACKAGES, "playwright>=1.50,<2", "XlsxWriter>=3,<4")
TEMPLATE_PACKAGES = ("PyYAML>=6,<7", "skia-pathops>=0.9.2,<1", "uharfbuzz>=0.50,<1")
PACKAGES_BY_MODE = {
    "inspect": INSPECT_PACKAGES, "morph": MORPH_PACKAGES, "cinematic": CINEMATIC_PACKAGES, "build": BUILD_PACKAGES,
    "all": BUILD_PACKAGES + TEMPLATE_PACKAGES + ("numpy>=1.26,<3",),
}


def ensure_template_engine(runtime: Path) -> Path:
    home = runtime / f"ppt-master-v{NATIVE_VERSION}"
    engine = home / "skills" / "ppt-master"
    if not home.resolve().is_relative_to(runtime):
        raise ValueError("模板引擎目录须留在当前项目的运行环境内。")
    guard = engine / "scripts" / "attribution_guard.py"
    if guard.is_file():
        return engine
    with TemporaryDirectory(prefix="native-", dir=runtime) as temporary:
        stage = Path(temporary)
        bundle = stage / "ppt-master.zip"
        with urlopen(NATIVE_URL, timeout=60) as download, bundle.open("wb") as stream:
            shutil.copyfileobj(download, stream)
        if sha256(bundle.read_bytes()).hexdigest() != NATIVE_SHA256:
            raise ValueError("PPT Master 发行包校验失败。")
        with ZipFile(bundle) as packaged:
            packaged.extractall(stage)
        if not (stage / "ppt-master" / guard.relative_to(home)).is_file():
            raise ValueError("PPT Master 发行包缺少验收脚本。")
        try:
            (stage / "ppt-master").rename(home)
        except OSError:
            if not guard.is_file():
                raise
    return engine



def install_signature(python: Path, packages: tuple[str, ...], mode: str) -> str:
    runtime = python.parent.parent
    pattern = "Lib/site-packages" if sys.platform == "win32" else "lib/python*/site-packages"
    installed = sorted(path.parent.name for site in runtime.glob(pattern)
                       for path in site.glob("*.dist-info/METADATA") if path.is_file())
    identity = (sys.executable, sys.version_info[:3], mode, packages, repr(os.environ.get("PLAYWRIGHT_BROWSERS_PATH")),
                installed)
    return sha256(repr(identity).encode("utf-8")).hexdigest()


def save_stamp(path: Path, signature: str) -> None:
    staged = None
    try:
        with NamedTemporaryFile(dir=path.parent, mode="w", encoding="ascii", delete=False) as stream:
            staged = Path(stream.name)
            stream.write(signature)
        staged.replace(path)
    finally:
        if staged is not None:
            staged.unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(description="在项目内准备 PPTX、离线网页和原模板改稿的运行环境。")
    parser.add_argument("project", type=Path, nargs="?", default=Path.cwd(), help="演示项目目录")
    parser.add_argument("--mode", choices=tuple(PACKAGES_BY_MODE), default="all",
                        help="inspect 检查旧稿，morph 改平滑动效，cinematic 做电影级改版，build 从网页构建，all 准备模板引擎")
    parser.add_argument("--refresh", action="store_true", help="重新检查并安装当前模式的依赖")
    parser.add_argument("--skip-browser", action="store_true",
                        help="跳过 Playwright Chromium 下载（适用于已安装系统 Chrome/Edge 的环境）")
    args = parser.parse_args()
    if sys.version_info < (3, 10):
        parser.error("初始化需要 Python 3.10 或更新版本。")
    project = args.project.resolve()
    runtime = (project / ".yf-ppt-runtime").resolve()
    if not runtime.is_relative_to(project):
        parser.error("运行环境须留在当前项目内。")
    python = runtime / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
    packages = PACKAGES_BY_MODE[args.mode]
    stamp = runtime / ".stamp"
    key = args.mode + (":no-browser" if args.skip_browser else "") + (NATIVE_SHA256 if args.mode == "all" else "")
    engine = None
    try:
        runtime.mkdir(parents=True, exist_ok=True)
        cached = (not args.refresh and python.is_file() and stamp.is_file()
                  and stamp.read_bytes() == install_signature(python, packages, key).encode("ascii"))
        if not cached:
            stamp.unlink(missing_ok=True)
            if not python.is_file():
                venv.create(runtime, with_pip=True)
            subprocess.run([str(python), "-m", "pip", "install", "--disable-pip-version-check", *packages], check=True)
            if args.mode in ("build", "all") and not args.skip_browser:
                subprocess.run([str(python), "-m", "playwright", "install", "chromium"], check=True)
        if args.mode == "all":
            engine = ensure_template_engine(runtime)
            subprocess.run([str(python), "-X", "utf8", str(engine / "scripts" / "attribution_guard.py")], check=True)
        if not cached:
            save_stamp(stamp, install_signature(python, packages, key))
    except (BadZipFile, OSError, ValueError, subprocess.CalledProcessError) as exc:
        parser.exit(1, f"yf-PPT 初始化失败：{exc}\n")
    print(f"Python：{python}")
    if engine is not None:
        print(f"模板引擎：{engine}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
