# yf-PPT 安装说明

下载 Release ZIP，解压并保留整个 `yf-ppt` 文件夹。Git 克隆时目录名也用 `yf-ppt`。将该目录放入工作台扫描的技能目录。

| 工作台 | 项目内的技能路径 | 调用方式 |
| --- | --- | --- |
| Codex | `.agents/skills/yf-ppt/SKILL.md` | 说“用 `$yf-ppt` 把这份材料做成可编辑 PPT”。 |
| Claude Code | `.claude/skills/yf-ppt/SKILL.md` | 选择 `/yf-ppt`。 |
| DeepSeek Harness | `.dsh/skills/yf-ppt/SKILL.md`、`.agents/skills/yf-ppt/SKILL.md` 或 [Harness 插件包](deepseek-harness.md) | 在对话中调用 `yf-ppt`。 |
| WorkBuddy 桌面版 | 从[技能面板导入](workbuddy.md)，或使用用户目录 `~/.workbuddy/skills/yf-ppt/SKILL.md` | 在新任务选择 `yf-ppt`。 |

Codex 和 Claude Code 也支持各自的用户级目录。其他使用 Agent Skills 的工作台按其目录规则安装。技能载入和脚本执行是两个环节，工作台需能运行本地命令并访问演示项目目录。

## 一次初始化

在全新工作台选择可以运行本机终端的任务。使用 Python 3.10 或更新版本，从已安装的技能目录运行一次初始化。将路径替换为当前技能与演示项目的实际路径。

```sh
python -X utf8 "<技能目录>/scripts/setup_runtime.py" "<项目目录>"
```

首次运行需要连接 Python 包源、Playwright 浏览器下载源和 GitHub。命令会在项目内的 `.yf-ppt-runtime` 创建 Python 环境并校验固定版模板引擎。随后用输出的 Python 路径执行构建及验收命令，原模板路线直接使用输出的模板引擎目录。Windows 的运行 Python 位于 `Scripts/python.exe`，macOS 和 Linux 位于 `bin/python`。换到另一个项目时，也可复用已经准备好的运行环境。

## 运行依赖

- 使用 Python 3.10 或更新版本。在当前项目的 Python 虚拟环境中运行 `python -m pip install pillow python-pptx playwright`。必要时将 `python` 改成 `python3` 或虚拟环境中的 Python 路径。
- HTML 转 PPTX 或视觉核验需要浏览器。优先探测已安装的 Chrome 或 Edge，也可执行 `python -m playwright install chromium`。PPTX 渲染需要 LibreOffice 和 `pdftoppm`。
- 原模板和旧稿编辑在当前项目使用初始化命令提供的 [PPT Master 引擎](native-pptx.md)。新建稿和普通网页路线使用分享包中的本地引擎。
- 有生图工具时可生成封面和配图。提供参考图或自行使用现有素材时也能完成制作。浏览器、Python 和生图的可用性随工作台及本机环境而异。

## 安装后自检

在新工作台用实际制作时会用到的 Python 运行下面的命令。自检尝试启动本机浏览器，分别报告 HTML 构建、PPTX 导出与 PPTX 渲染能力。

```sh
python "<技能目录>/scripts/doctor.py"
```

只构建离线 HTML 时加 `--html-only`。命令还支持 `--json`，供工作台判断哪些流程可以运行。LibreOffice 或 Keynote 和 `pdftoppm` 的检测结果用于判断是否能做 PPTX 图像核验。

升级时用新版 `yf-ppt` 文件夹替换原技能目录。原演示项目仍按原有目录使用。预览台遇到缺少本版导出记录的 PPTX 会显示待重新导出，原有文件仍可在项目的 `dist/` 打开。

[Agent Skills 规范](https://agentskills.io/specification) · [Codex 技能目录](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills) · [Claude Code 技能目录](https://code.claude.com/docs/en/skills#choose-where-skills-load) · [DeepSeek Harness 技能目录](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/subsystems/skills.md#local-discovery-priority)
