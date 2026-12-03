# yf-PPT 安装说明

下载 Release ZIP，解压并保留整个 `yf-ppt` 文件夹。Git 克隆时目录名也用 `yf-ppt`。将该目录放入工作台扫描的技能目录。

| 工作台 | 项目内的技能路径 | 调用方式 |
| --- | --- | --- |
| Codex | `.agents/skills/yf-ppt/SKILL.md` | 说“用 `$yf-ppt` 把这份材料做成可编辑 PPT”。 |
| Claude Code | `.claude/skills/yf-ppt/SKILL.md` | 选择 `/yf-ppt`。 |
| DeepSeek Harness | `.dsh/skills/yf-ppt/SKILL.md` 或 `.agents/skills/yf-ppt/SKILL.md` | 在对话中调用 `yf-ppt`。 |

Codex 和 Claude Code 也支持各自的用户级目录。其他使用 Agent Skills 的工作台按其目录规则安装。技能载入和脚本执行是两个环节，工作台需能运行本地命令并访问演示项目目录。

## 运行依赖

- 使用 Python 3.10 或更新版本。在当前项目的 Python 虚拟环境中运行 `python -m pip install pillow python-pptx playwright`。必要时将 `python` 改成 `python3` 或虚拟环境中的 Python 路径。
- HTML 转 PPTX 或视觉核验需要浏览器。优先探测已安装的 Chrome 或 Edge，也可执行 `python -m playwright install chromium`。PPTX 渲染需要 LibreOffice 和 `pdftoppm`。
- 原模板和旧稿编辑使用 [PPT Master](native-pptx.md) 作为单独的依赖。新建稿和普通网页路线可以直接使用分享包中的本地引擎。
- 有生图工具时可生成封面和配图。提供参考图或自行使用现有素材时也能完成制作。浏览器、Python 和生图的可用性随工作台及本机环境而异。

[Agent Skills 规范](https://agentskills.io/specification) · [Codex 技能目录](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills) · [Claude Code 技能目录](https://code.claude.com/docs/en/skills#choose-where-skills-load) · [DeepSeek Harness 技能目录](https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/subsystems/skills.md#local-discovery-priority)
