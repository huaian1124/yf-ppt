# DeepSeek Harness 安装与制作

## 安装

### 通用技能目录

从 [GitHub Releases](https://github.com/huaian1124/yf-ppt/releases/latest) 下载 `yf-PPT.zip`。保留完整 `yf-ppt` 目录，放到当前已选工作区的 `.dsh/skills/yf-ppt/` 或 `.agents/skills/yf-ppt/`，或放到用户目录 `~/.dsh/skills/yf-ppt/`。在使用技能和终端工具的会话中说「用 yf-PPT 把这个项目做成可编辑的 PPT，保留原生表格和数据图表」。会话工具可用时按名称 `yf-ppt` 加载技能。

### Harness 插件包

从 [GitHub Releases](https://github.com/huaian1124/yf-ppt/releases/latest) 下载 `dsh-yf-ppt-2.11.0.tgz`，用 Harness 的插件管理安装到使用中的 Profile。CLI Web 版的例子如下，使用实际文件绝对路径。

```sh
dsh plugin --profile web add "<下载目录>/dsh-yf-ppt-2.11.0.tgz"
```

完成安装后在该 Profile 开新会话。插件通过 Harness 技能注册接口暴露与 ZIP 相同的 `yf-ppt` 指引和本地资源。Native 插件与技能目录任选一种安装方式。Windows 的 Desktop 自带 CLI 位于安装目录的 `resources/runtime/cli/bin/dsh.cmd`。具体桌面入口以安装版本为准，项目技能目录可直接使用。

## 制作和验收

1. 调用宿主 `skill` 工具加载 `yf-ppt`，用结果中的技能资源目录定位 `scripts/`、`engine/` 与 `references/`。用当前会话工作区保存演示项目。如果插件目录在会话权限范围外，请将完整技能放进项目扫描的技能目录。
2. 用工作台提供的执行工具运行 Python。Windows 有 `pwsh` 时使用 PowerShell 命令，Linux 或 macOS 有 `bash` 时使用该工具。每次调用使用工作目录和实际绝对路径。先跑 `python "<技能目录>/scripts/doctor.py" --json`。根据结果使用 PPTX、仅 HTML 或原模板路线。安装依赖见[通用安装说明](install.md)。
3. 使用当前会话已经接入的生图工具生成封面、配图或逐页设计稿。能读图与能生图是两种能力。如果当前会话仅能读图，可以使用用户参考图、现有配图或已选主题直接制作可编辑稿。付费或外部生图服务按用户选择启用。
4. 数值和文案核对后，运行 `build.py export` 或 `build.py export --html-only`，按[本地流程](codex-local.md)逐页验收。需要用户选封面或看改稿进度时，在消息中给项目内 `review.html` 的有效路径。预览页随演示项目打开，`dist/deck.html` 可作为独立网页交付。
5. 完成后，有 `present` 工具时用它提交会话工作区中的主要成品，例如 `{"files":[{"path":"演示项目/dist/deck.pptx","description":"可编辑的 PowerPoint"}]}`。同时交付网页版时可另加 `dist/deck.html`。命令行或未提供该工具的会话可给出可访问的文件路径。

### Windows 沙箱中的浏览器检查

写入工作区权限可运行 `build.py export --html-only`。PPTX 新建流程还需要 Playwright 启动并控制浏览器。若自检发现终端无法启动浏览器，使用 Harness 提供的单次审批（如当前 Profile 提供），或在本机终端执行下列命令，把成品保留在原工作区供 Harness 读取和交付。

```powershell
python -X utf8 "<技能目录>/scripts/build.py" export "<工作区内的演示项目目录>"
```

[Harness 技能发现](https://deepseek-harness.github.io/deepseek-harness/reference/subsystems/skills) · [安装插件](https://deepseek-harness.github.io/deepseek-harness/en/develop/basic/publish) · [成品交付工具](https://deepseek-harness.github.io/deepseek-harness/en/reference/tool-catalog#deepseek-ai-dsh-tool-present)
