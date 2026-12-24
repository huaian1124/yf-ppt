---
name: yf-ppt
description: 制作和修改可编辑 PPT、PPTX、幻灯片及演示文稿（slides / presentation / deck）。适用于答辩、汇报、路演、模板填充、整稿翻新、原生转场、结构检查和离线网页演示。
license: MIT
metadata:
  version: "4.10.0"
---

# yf-PPT v4.10.0

按任务只读对应入口；优先保留用户模板、原话与改动范围。

- 新建/整稿翻新读[可编辑首稿](references/first-draft.md)，按需查[版式与图解](references/diagrams-and-layouts.md)、[原生翻页库](references/page-turns.md)、[v3 进阶指南](references/v3-pro-guide.md)（官方模板直注/21色板/微排版）。先排最难内页，按听众决策组织标题、证据与边界。
- [原稿局改](references/native-pptx.md) · [已有 PPTX 平滑改版](references/morph-dynamic.md) · [全稿换页](references/native-motion.md) · [小组汇报](references/group-report.md)
- [离线网页](references/web-slides.md) · [静态稿与选图](references/create-deck.md) · [电影级改版](references/cinematic.md) · [1080p 120fps 视频](references/high-motion.md)

转场按内容关系选[原生翻页库](references/page-turns.md)；相邻可见页默认延续同一可编辑主体（文/框/纸页/分栏），连续搬图控制在页对 1/5 内，禁切黑闪白与 `prism`，`blinds` 仅首尾至多两次。先排三页看起中落，缩短路径与尺度差再调速，复核 `quality.motion_review` 与 `layout_overlaps`（见[分镜与对照](references/native-motion.md#从参考到分镜)）。静态、模板与局改按约定验收。

1920×1080 下正文、表、图解及关键短词 ≥28px（14pt），页脚 ≥22px；全幅图优先 2560×1440。正文对比 ≥4.5∶1，关键线 ≥3∶1。核去色图、[图表与讲稿](references/chart-delivery.md)，逐页看成图并试播，区分结构、回退与实测帧率。已有 PPTX/ZIP 先核回执，手工稿用 `--out-name` 另存，保持原子提交。

[审美手册](references/aesthetic-mastery.md) · [排障](references/repair.md) · [安装](references/install.md) · [Antigravity](references/antigravity.md) · [Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
