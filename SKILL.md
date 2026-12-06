---
name: yf-ppt
description: 制作原生可编辑的 PowerPoint、改已有 PPTX 或填充模板、生成独立网页幻灯片。也可只读检查 PPTX 的可编辑对象和局部改稿范围。适用于答辩、汇报、课件、项目演示、AI 封面选稿、逐页改稿和 PPT 转网页。
license: MIT
metadata:
  version: "1.6.0"
---

# yf-PPT

按交付物选流程。旧稿用途会改变成品时，确认是保留原版式还是重新设计。

- 检查对象可编辑性、改动页范围：用[只读结构验收](references/native-pptx.md#只读结构验收)，限定页码用 --allow-pages。
- 修改已有 PPTX 或沿用母版、布局和原生对象：读[原生改稿](references/native-pptx.md)，从副本制作并逐页核对。
- 仅交离线 HTML 或网页放映：读[网页演示](references/web-slides.md)，用 build.py --html-only。
- 新建或翻新可编辑 PPTX：按[设计、还原和验收](references/create-deck.md)用逐页 HTML 分片与共享主题出稿。已有分片时只改指定页和同页数据。

先选运行模式，首次见[初始化与工作台入口](references/install.md)。轻量检查与 HTML 可直接运行对应命令。DeepSeek Harness 和 WorkBuddy 另见[Harness](references/deepseek-harness.md)及[WorkBuddy](references/workbuddy.md)。

按用户要求核对文案、原始数据、引用及改动范围。将文字、表格和图表重建为可编辑对象。比对设计、HTML 和最终 PPTX，再给出所需文件及点击路径。[本地构建和验收命令](references/codex-local.md)
