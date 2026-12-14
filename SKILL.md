---
name: yf-ppt
description: 制作和修改可编辑 PPT、PPTX、幻灯片及演示文稿（slides / presentation / deck）。适用于答辩、汇报、路演、模板填充、整稿翻新、原生转场、结构检查和离线网页演示。
license: MIT
metadata:
  version: "2.20.0"
---

# yf-PPT v2.20.0

按任务只读对应入口；先保留用户模板、原话和改动范围。

- 新建与整稿翻新读[可编辑首稿](references/first-draft.md)，按需查[版式与原生图解](references/diagrams-and-layouts.md)、[原生翻页库](references/page-turns.md)。先试最难的内页，按听众决策排布标题、证据与限制。
- [原稿局改](references/native-pptx.md) · [已有 PPTX 平滑改版](references/morph-dynamic.md) · [全稿换页](references/native-motion.md) · [小组汇报](references/group-report.md)
- [离线网页](references/web-slides.md) · [静态稿与选图](references/create-deck.md) · [电影级改版](references/cinematic.md) · [1080p 120fps 视频](references/high-motion.md)

转场优先从[原生翻页库](references/page-turns.md)按内容关系选择；默认每对相邻可见页延续同一可编辑主体（文字、框、纸页或分栏），避免连续搬动图片（图片位移/变焦控制在全稿页对 1/5 内），禁突然切黑闪白与 `prism`，`blinds` 仅首尾至多两次。先排连续三页看首帧/中段/落点，缩短路径与尺度差再调时长，复核 `quality.motion_review` 与 `quality.layout_overlaps`（详见[分镜与对照](references/native-motion.md#从参考到分镜)）。指定静态、原模板与局改按约定验收。

1920×1080 下正文、表格、图解及关键短词 ≥28px（14pt），页脚 ≥22px；全屏图优先 2560×1440。正文对比 ≥4.5∶1，关键线条 ≥3∶1。核对去色图、[图表与讲稿](references/chart-delivery.md)，逐页看成图并试播，区分结构、兼容回退与实测帧率。已有 PPTX/ZIP 先核回执，手工稿用 `--out-name` 另存，保留原子提交。

[审美手册](references/aesthetic-mastery.md) · [排障](references/repair.md) · [安装](references/install.md) · [Antigravity](references/antigravity.md) · [Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
