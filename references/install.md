# yf-PPT 安装说明

下载 Release ZIP，解压并保留整个 `yf-ppt` 文件夹。Git 克隆时目录名也用 `yf-ppt`。将该目录放入工作台扫描的技能目录。

| 工作台 | 项目内的技能路径 | 调用方式 |
| --- | --- | --- |
| Codex | `.agents/skills/yf-ppt/SKILL.md` | 说“用 `$yf-ppt` 把这份材料做成可编辑 PPT”。 |
| Claude Code | `.claude/skills/yf-ppt/SKILL.md` | 选择 `/yf-ppt`。 |
| DeepSeek Harness | `.dsh/skills/yf-ppt/SKILL.md`、`.agents/skills/yf-ppt/SKILL.md` 或 [Harness 插件包](deepseek-harness.md) | 在对话中调用 `yf-ppt`。 |
| WorkBuddy 桌面版 | 从[技能面板导入](workbuddy.md)，或使用用户目录 `~/.workbuddy/skills/yf-ppt/SKILL.md` | 在新任务选择 `yf-ppt`。 |
| Antigravity | `.agents/skills/yf-ppt/SKILL.md` 或 `~/.gemini/config/skills/yf-ppt/SKILL.md` | 在 App 或 CLI 中选择 `/yf-ppt`。 |
| 豆包工作电脑版 | 上传 `yf-PPT-Doubao.zip` | 在任务中选择 `yf-ppt`，并提供实际工作目录。 |

Codex 和 Claude Code 也支持各自的用户级目录。其他使用 Agent Skills 的工作台按其目录规则安装。技能载入和脚本执行是两个环节，工作台需能运行本地命令并访问演示项目目录。

## Antigravity

把 `yf-PPT-Antigravity.zip` 解压到 Antigravity 打开的项目根目录，确认 `.agents/skills/yf-ppt/SKILL.md` 存在。跨项目使用时，从通用 ZIP 取出整个 `yf-ppt` 文件夹，放入 `~/.gemini/config/skills/`。两种作用域按实际使用选其一。在 Antigravity App 新会话选择 `/yf-ppt`。CLI 也可先用 `/skills reload` 刷新列表。 [Google Antigravity 技能文档](https://antigravity.google/docs/skills)

使用任务终端访问当前项目和对应的技能文件，按下文选择初始化模式。用 `dist/` 交付 PPTX 或离线 HTML，同时提供 `review.html` 的项目内路径。终端环境受限时，先实测当前环境能够运行的导出步骤，再报告对应成品。 [Antigravity 终端沙箱](https://antigravity.google/docs/sandbox-mode)

## 豆包工作

在电脑版的「插件·技能·伙伴」中选择「技能 → 添加 → 上传技能」，上传 `yf-PPT-Doubao.zip`。ZIP 根目录含 `SKILL.md`，脚本、素材与参考文件一同导入。选择 `yf-ppt` 后将已有 PPTX、文字材料与预期交付格式告诉豆包。 [豆包工作技能帮助](https://www.doubao.com/work/docs/zh-cn/articles/081010973544) · [豆包开放平台打包说明](https://open.doubao.com/document/doubao-developer-guide/skill-integration-guide)

优先用可读写文件并能执行 Python 的本地任务。先让技能定位当前工作目录和完整技能目录，再按实际权限运行构建或验收。云电脑使用自己的 Python、浏览器、字体和素材文件。确认导出的 `.pptx` 确实存在并回读可编辑对象后，再在产物区交付。终端或依赖不可用时，可将制作中的源稿保存在工作区，使用可运行这些脚本的终端完成导出。

## 一次初始化

推荐在全新工作台使用 Python 3.11 或更新版本，从已安装的技能目录运行一次初始化。将路径替换为当前技能与演示项目的实际路径。

```sh
python -X utf8 "<技能目录>/scripts/setup_runtime.py" "<项目目录>"
```

| 任务 | 初始化选项 | 安装内容 |
| --- | --- | --- |
| 只读检查 PPTX、限制改稿范围 | `--mode inspect` | `python-pptx` 及其依赖。 |
| 给现有 PPTX 重做原生平滑动效 | `--mode morph` | `python-pptx`、Pillow、NumPy。 |
| 电影级镂空、视频和原生转场 | `--mode cinematic` | 平滑动效依赖，以及 SciPy、OpenCV Headless、PyMuPDF。视频另需 FFmpeg 和 FFprobe，静态验收另需 LibreOffice。 |
| 从 HTML 分片和素材导出新 PPTX | `--mode build` | 新稿导出依赖与 Chromium。 |
| 改现有 PPTX 模板 | `--mode all`，也可省略 | 新稿导出依赖、Chromium 与经 SHA-256 校验的 PPT Master。 |

首次运行需要访问所选模式对应的包或下载源。同一项目、模式、解释器和依赖清单可以复用安装结果。手工清理浏览器缓存或需要补装组件时传 --refresh。命令在项目内建立 `.yf-ppt-runtime`，再次以其他模式初始化同一项目会在原环境补齐依赖。随后用命令输出的 Python，旧模板路线也使用输出的模板引擎目录。Windows 对应 `Scripts/python.exe`，macOS 和 Linux 对应 `bin/python`。只交离线 HTML 时可直接用标准库构建，无需上述初始化。

## 运行依赖

- 使用 Python 3.10 或更新版本。Python 3.11 及以上在当前项目的虚拟环境运行 `python -m pip install "Pillow>=13,<14" python-pptx playwright`。Python 3.10 可以继续运行纯标准库网页流程，旧项目初始化会沿用兼容的 Pillow 版本，处理外部图片前建议升级解释器并创建新的项目环境。必要时将 `python` 改成 `python3` 或虚拟环境中的 Python 路径。
- HTML 转 PPTX 或视觉核验需要浏览器。优先探测已安装的 Chrome 或 Edge，也可执行 `python -m playwright install chromium`。PPTX 渲染需要 LibreOffice 和 `pdftoppm`。
- 原模板和旧稿编辑在当前项目使用初始化命令提供的 [PPT Master 引擎](native-pptx.md)。新建稿和普通网页路线使用分享包中的本地引擎。
- 有生图工具时可生成封面和配图。提供参考图或自行使用现有素材时也能完成制作。浏览器、Python 和生图的可用性随工作台及本机环境而异。

## 安装后自检

在新工作台用实际制作时会用到的 Python 运行下面的命令。自检尝试启动本机浏览器，分别报告 HTML 构建、PPTX 导出与 PPTX 渲染能力。

```sh
python "<技能目录>/scripts/doctor.py"
```

只构建离线 HTML 时加 `--html-only`。命令还支持 `--json`，供工作台判断哪些流程可以运行。LibreOffice 或 Keynote 和 `pdftoppm` 的检测结果用于判断是否能做 PPTX 图像核验。

升级时用新版 `yf-ppt` 文件夹替换原技能目录。兼容旧导出记录，组图在首次重导时会更新编码记录。若需要覆盖没有回执或手工改过的成品，请改用新文件名或新目录。原演示项目仍按原有目录使用。预览台遇到缺少本版导出记录的 PPTX 会显示待重新导出，原有文件仍可在项目的 `dist/` 打开。

[Agent Skills 规范](https://agentskills.io/specification) · [Codex 技能目录](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills) · [Claude Code 技能目录](https://code.claude.com/docs/en/skills#choose-where-skills-load) · [DeepSeek Harness 技能目录](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/subsystems/skills.md#local-discovery-priority)
