from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.request import urlopen
import venv
from zipfile import BadZipFile, ZipFile


NATIVE_VERSION = "6.7.2"
NATIVE_URL = f"https://github.com/hugohe3/ppt-master/releases/download/v{NATIVE_VERSION}/ppt-master-skill-v{NATIVE_VERSION}.zip"
NATIVE_SHA256 = "b93c5ef3a52ae1f0d1412aa9b85aae6706b769ed3e8cf5b1682dec1cbbf2860f"
INSPECT_PACKAGES = ("python-pptx>=1.0,<2",)
BUILD_PACKAGES = (*INSPECT_PACKAGES, "Pillow>=10,<14", "playwright>=1.50,<2", "XlsxWriter>=3,<4")
TEMPLATE_PACKAGES = ("PyYAML>=6,<7", "skia-pathops>=0.9.2,<1", "uharfbuzz>=0.50,<1")
PACKAGES_BY_MODE = {"inspect": INSPECT_PACKAGES, "build": BUILD_PACKAGES, "all": BUILD_PACKAGES + TEMPLATE_PACKAGES}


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


def main() -> int:
    parser = argparse.ArgumentParser(description="在项目内准备 PPTX、离线网页和原模板改稿的运行环境。")
    parser.add_argument("project", type=Path, nargs="?", default=Path.cwd(), help="演示项目目录")
    parser.add_argument("--mode", choices=tuple(PACKAGES_BY_MODE), default="all",
                        help="inspect 检查旧稿，build 从网页构建新稿，all 包含原模板改稿")
    args = parser.parse_args()
    if sys.version_info < (3, 10):
        parser.error("初始化需要 Python 3.10 或更新版本。")
    project = args.project.resolve()
    runtime = (project / ".yf-ppt-runtime").resolve()
    if not runtime.is_relative_to(project):
        parser.error("运行环境须留在当前项目内。")
    python = runtime / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
    engine = None
    try:
        if not python.is_file():
            venv.create(runtime, with_pip=True)
        subprocess.run([str(python), "-m", "pip", "install", "--disable-pip-version-check",
                        *PACKAGES_BY_MODE[args.mode]], check=True)
        if args.mode != "inspect":
            subprocess.run([str(python), "-m", "playwright", "install", "chromium"], check=True)
        if args.mode == "all":
            engine = ensure_template_engine(runtime)
            subprocess.run([str(python), "-X", "utf8", str(engine / "scripts" / "attribution_guard.py")], check=True)
    except (BadZipFile, OSError, ValueError, subprocess.CalledProcessError) as exc:
        parser.exit(1, f"yf-PPT 初始化失败：{exc}\n")
    print(f"Python：{python}")
    if engine is not None:
        print(f"模板引擎：{engine}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
