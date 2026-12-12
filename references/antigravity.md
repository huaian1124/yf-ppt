# Antigravity 专属安装与运行指南

> 本指南覆盖 Google Antigravity 桌面端 / IDE 下的技能注册、Windows 沙盒 Python 排雷、低耗时浏览器复用与视觉验收闭环。通用跨平台安装见 [安装指南](install.md)。

## 1. 技能注册路径（二选一）

- **用户全局生效（推荐，跨所有工作区可用）**：将完整 `yf-ppt` 目录放置于 `%USERPROFILE%\.gemini\config\skills\yf-ppt`（macOS/Linux 为 `~/.gemini/config/skills/yf-ppt`）。
- **单项目级生效**：将完整 `yf-ppt` 目录放置于当前工作区 `<workspace>\.agents\skills\yf-ppt`。

## 2. 先行自检与 Windows Store `python.exe`（退出码 9009）排雷

在 Antigravity 终端首次执行脚本前，先运行一次只读自检：

```powershell
py -3 -X utf8 "<skill>\scripts\doctor.py" --json
```

若直接调用 `python` 返回退出码 **`9009`** 或提示打开 Microsoft Store（Windows 应用执行别名占位符），按以下步骤定位真实 Python 解释器（需 Python 3.10+，推荐 Python 3.11+ 与 Pillow 13）：

```powershell
# 列出本机全部真实已安装 Python 路径
py -0p
# 优先使用 3.11+ 版本初始化项目独立运行时
py -3 -X utf8 "<skill>\scripts\setup_runtime.py" "<deck>" --mode build --skip-browser
```

- **复用系统 Chrome / Edge**：本机已安装 Chrome 或 Edge 时，传入 `--skip-browser` 可跳过 ~200MB Playwright Chromium 下载，同时将跳过标记写入 `.stamp`（后续如需补装内置 Chromium，去掉 `--skip-browser` 重跑即可自动补齐）。

## 3. Windows PowerShell 5.1 命令规范

Antigravity Windows 默认终端为 Windows PowerShell 5.1，执行 `yf-ppt` 脚本时务必遵守：
1. **禁用 `&&` 与 `||`**：多条命令用 `;` 或换行分隔，并在开头加 `$ErrorActionPreference = 'Stop'` 或检查 `$LASTEXITCODE`。
2. **强制 UTF-8**：所有 Python 命令统一加 `-X utf8`，避免中文日志、JSON 报告或文件路径在 GBK 控制台乱码。
3. **显式绝对路径**：不要依赖跨调用 `cd`，直接向 `build.py` / `verify_first_draft.py` 传入项目与技能的完整路径。

## 4. Antigravity 视觉验收与离线降级闭环

1. **定制 2K 视觉素材**：优先调用 Antigravity 图像生成能力产出 `2560×1440` 同画风建筑/光学/材质摄影，落盘到 `<deck>\assets\media\`，严禁外链 URL 与低清拉伸图。
2. **一键出稿与门禁**：
   ```powershell
   & "<deck>\.yf-ppt-runtime\Scripts\python.exe" -X utf8 "<skill>\scripts\build.py" first-draft "<deck>"
   & "<deck>\.yf-ppt-runtime\Scripts\python.exe" -X utf8 "<skill>\scripts\verify_first_draft.py" "<deck>\dist\deck.pptx" --compact --strict-aesthetic
   ```
3. **渲染截屏与去色审计**：执行 `verify_deck.py --skip-pptx` 生成逐页截图，再跑 `aesthetic_audit.py <render_dir> --compact` 核验 `P95 - P05` 灰度层次；必要时通过独立视觉子代理检查 `overview-color.png` / `overview-grayscale.png`（避免在超长代码主会话直接读入大量大图）。
4. **无浏览器/沙盒受限降级**：若当前环境禁止启动浏览器，先跑 `build.py export "<deck>" --html-only` 完成离线 HTML（含 `srcset` 内联与 `python -S` 主题保真）及 `review.html` 核对，再在具备浏览器权限的本地终端补跑 `build.py first-draft "<deck>"`。
