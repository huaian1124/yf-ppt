---
name: yf-ppt
description: 制作 PPT、PPTX、幻灯片及演示文稿，用于答辩、汇报、路演和整稿翻新。默认交付 2K 级清晰度、120fps 流畅、按题材匹配 5 大原生动态家族（剧场百叶×叠卡手风琴/极简工程电梯轨×正交视差/电影双幕推镜/光圈拨轮/按需折扇花瓣）与反 AI 味策展审美的可编辑 PPTX 首稿，同时完整支持原模板局部改稿、结构验收、离线 HTML 与高刷视频素材。
license: MIT
metadata:
  version: "2.11.0"
---

# yf-PPT v2.11.0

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

红线：禁 3D `prism` 硬盒与空壳顿挫；**禁每稿千篇一律套折扇/花瓣**（按题材从 5 大原生动效家族择优选配，百叶 `blinds` 仅限首尾 `<=2` 次）；禁 Tailwind/紫蓝渐变且禁无脑全篇套暖米白默认皮（7 套按题材策展色板含 `apple-keynote` + `extract_palette.py` 抽色，纯标准库 `python -S` 同样保真生效且 WCAG ≥4.5:1 自动校准）；同级要点优先 `.unified-panel` 发丝面板、中英混排加半角空格；**尾页由 AI 按题材自主三选一（`smart_finale` 严审原始类型禁 `[]`/空动作、前缀无关语义标记+逐行核验、保留数字 `0`；单页显式尾页与 ≥2 页中英文致谢/业务场景统一阻断）**；`1920×1080`（全屏图折算裁切与画外放大真实可见宽且取消 400px 豁免）顶层/组合/表格/继承/短正文均 `>=28px(14pt)`；组图按数字页号统一 `s1`/`s01`，仅重编变化页。已有 PPTX、ZIP 和编号图片先核对导出记录，手工改稿另存，局部选图用独立目录及压缩包。自动尾页提示未展示的行动或指标。成品与独立 `preview` 均走原子事务，异常查 [修复索引](references/repair.md)。

环境：[安装](references/install.md) · [DeepSeek Harness](references/deepseek-harness.md) · [WorkBuddy](references/workbuddy.md)
