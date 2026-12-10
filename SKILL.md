---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片及演示文稿，用于答辩、汇报、路演和整稿翻新。默认交付高清 1080p、120fps 流畅、全稿多样化原生动态转场的可编辑 PPTX 首稿，同时完整支持原模板局部改稿、结构验收、离线 HTML 放映与 1080p 120fps 视频素材。
license: MIT
metadata:
  version: "1.16.0"
---

# yf-PPT

> **低 Token 按需加载规则**：先命中下表唯一路由，**只读该行对应单篇文档即可开工，切勿预读无关参考**。常规新建/整稿翻新只读 [可编辑原生首稿](references/first-draft.md) 即可覆盖完整全流程。

| 任务场景 | 唯一入口（完整功能保留） |
| --- | --- |
| **新建 PPT / 整稿翻新（默认）**：高清 1080p、120fps 友好、多样化原生动态转场（旋转光圈/拨轮/透镜/横竖卡 Morph/棱柱/双段电影收尾）+ 可编辑文字表格图表 | [可编辑原生首稿](references/first-draft.md) |
| **保留旧 PPTX 母版/布局或局部改页 / 只读结构验收** | [原生改稿与结构验收](references/native-pptx.md) |
| **纯网页放映 / 液态玻璃 / 离线单文件 HTML 模板** | [网页与模板流程](references/web-slides.md) |
| **快速套用圆窗目录 + 双段收尾小组汇报 JSON（支持 `--style cinema`）** | [动态小组汇报](references/group-report.md) |
| **既有 PPTX 原生平滑改版（无视频）** | [原生平滑改版](references/morph-dynamic.md) · [全稿原生动态换页](references/native-motion.md) |
| **显式要求 1080p 120fps 内嵌视频 / 镂空数字玻璃卡 / 预烘焙暗角** | [电影级原生改版](references/cinematic.md) · [高刷视频素材](references/high-motion.md) |
| **纯静态导出 / 生图选稿还原流程** | [设计、还原与导出](references/create-deck.md) |

核心铁律：一页一结论；真实数据保口径来源，示例标明示例；交付前必跑校验并看实际渲染图；验收异常查 [修复索引](references/repair.md)。

环境与工作台：[安装与初始化](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
