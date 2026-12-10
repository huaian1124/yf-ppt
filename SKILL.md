---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片及演示文稿，用于答辩、汇报、路演和整稿翻新。默认交付高清 1080p、120fps 流畅、有机电影级原生动态转场（花瓣旋转/同轴折扇/电影双幕推镜/透视胶囊浪/轮盘变焦/光圈拨轮）的可编辑 PPTX 首稿，同时完整支持原模板局部改稿、结构验收、离线 HTML 与 1080p 120fps 视频素材。
license: MIT
metadata:
  version: "2.2.0"
---

# yf-PPT v2.2.0

> 按需路由：**只读命中场景对应的 1 篇文档即可开工**，勿预读其余参考。常规新建/整稿翻新只读 [可编辑原生首稿](references/first-draft.md)。

| 场景 | 唯一入口（完整功能保留） |
| --- | --- |
| 新建/翻新（默认：1080p 120fps + 有机动态转场 + 可编辑字表图） | [可编辑原生首稿](references/first-draft.md) |
| 旧 PPTX 保留母版局部改页 / 只读结构验收 | [原生改稿与结构验收](references/native-pptx.md) |
| 网页放映 / 液态玻璃 / 离线 HTML 模板 | [网页与模板流程](references/web-slides.md) |
| 小组汇报 JSON（圆窗 + 双段收尾，支持 `--style cinema`） | [动态小组汇报](references/group-report.md) |
| 既有 PPTX 原生平滑改版（无视频） | [原生平滑改版](references/morph-dynamic.md) · [全稿原生动态换页](references/native-motion.md) |
| 1080p 120fps 内嵌视频 / 镂空卡 / 预烘焙暗角 | [电影级原生改版](references/cinematic.md) · [高刷视频素材](references/high-motion.md) |
| 纯静态导出 / 生图选稿还原 | [设计、还原与导出](references/create-deck.md) |

红线：禁生硬 3D `prism`/方块切页，用有机 Morph 造多样性；内容页零空壳顿挫；自动 OKLCH 色阶与双字体强对比（推 `editorial-tech`）立层级；数据保来源；验收看彩图+灰度分层（`aesthetic_audit.py`），异常查 [修复索引](references/repair.md)。

环境：[安装](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
