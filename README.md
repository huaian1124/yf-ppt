# yf-PPT v2.15.0

制作、修改和验收可编辑演示文稿。先确定听众看完要做的决定，再从材料选择图表、算式、原话或实物。保留原模板和局部修改范围。

## v2.15.0 的变化

- **改数后指出哪些内容可能过时。** 构建时原子保存图表读数快照并输出 `value_diffs`；声明 `data-yf-count-source` 的计数图自动核对亮格数并严格区分 `0`、缺测 `null` 与闭馆/停用三态；声明 `data-yf-review-source` 的比例说明与关联讲稿输出 `stale_reviews` 复查提示，绝不误改未标记原文（如「24 小时自助还书」）。参阅[图表和标注示例](references/chart-delivery.md)。
- **按需将背景风险定位到具体区域。** 保留纯底快速校验（纯色页零额外渲染）；仅当文字、图例或细线/空心轮廓压在照片、渐变、斜纹或透明层上时，按需截取背景采样局部最低对比度并给出建议移位或裁剪方向；PPTX 侧输出结构化 `background_risks`，无法还原真实底色时不编造分数。
- **对象联动延伸到语义、单位与静态/模板边界。** `pair_report` 为每对同名对象并排输出起点、终点与单位 `subject_pairs`，同名但单位冲突（如「108 元 → 108 人」）必提醒核对；支持显式计数器 `yf-counter=1` 与 `--delivery-mode static|template` 保留静态稿与原模板边界。
- **设计进修精华沉淀。** 综合 26 份设计技能选读与 7 段教学分析修订[从材料到版面](references/aesthetic-mastery.md)，补齐字偶间距与等宽数字列、换底先挪后遮、细线独立核对、数据终值不回弹与 4 条明确不带入的机械反模式。

## 能做什么

| 我想做什么 | 对应流程 |
| --- | --- |
| 从零做一份可编辑的答辩或汇报 PPT | 默认按题材组织版式与跨页动作。首稿以原生对象连续换页，文字、表格和数据图表可编辑，无需播放视频。 [可编辑原生首稿](references/first-draft.md) |
| 沿用学校模板，或只改旧 PPT 中指定的页 | 在副本上用 PPT Master 处理原生对象，并回读母版、布局、图表和未编辑页。 |
| 做动态小组汇报，或把封底做成结论与下一步 | 生成原生分瓣圆窗、同章 Morph 和两段结尾。附原创可重生成样稿、静态版和视频封底流程。 [动态小组汇报](references/group-report.md) |
| 给已有 PPT 做连贯的平滑翻页 | 先诊断原稿，再在新 PPTX 中重建跨页锚点和页内节奏。保留文字、图表、备注和隐藏页。 [原生 Morph 流程](references/morph-dynamic.md) |
| 做电影级高刷的硬件展示、科研汇报或产品发布 | 用原生棱柱和 Morph 衔接章节，给内容页加真 Alpha 镂空卡，为封面封底嵌入静音循环视频。默认 720p 60 fps，可选 1080p 120 fps。 [电影级原生改版](references/cinematic.md) |
| 做全稿原生动态换页 | 圆环拆分、摆光揭幕、固定窗景贯穿相邻幻灯片。放映端按原生 Morph 转动、移动和缩放对象。附无视频可编辑样稿。 [全稿原生动态换页](references/native-motion.md) |
| 生成高刷视频素材 | 对指定图片逐帧生成 1920×1080、120 fps 的静音视频，可用于明确需要视频背景的页面。 [高刷视频素材](references/high-motion.md) |
| 检查别人交的 PPT 是否可编辑，或确认改稿动了哪些页 | 逐页统计原生对象和内嵌图表数据。对照原稿可报告改动、增删和重排，并校验改稿是否超出约定页码。 |
| 做浏览器里的演示 | 按讲稿选择 3D、2.5D 或轻量 2D。可为照片封面添加液态玻璃，生成可独立离线放映的 HTML。支持对已有 HTML 只替换讲稿节点。 [网页与模板工作流](references/web-slides.md) |

## 安装和验证

从 [GitHub Releases](https://github.com/huaian1124/yf-ppt/releases/latest) 下载对应的发行包。

| 工作台 | 发行包与安装方式 |
| --- | --- |
| Codex、Claude Code 和其他 Agent Skills 工作台 | 解压 `yf-PPT.zip`，将 `yf-ppt` 目录放进[技能目录](references/install.md)。 |
| DeepSeek Harness | 用 `dsh-yf-ppt-2.15.0.tgz` 安装到目标 Profile，也可将通用 ZIP 解压到技能目录。见 [Harness 工作流](references/deepseek-harness.md)。 |
| WorkBuddy 桌面版 | 在技能页上传 `yf-PPT-WorkBuddy.zip`。本地目录、依赖检查和成品预览见 [WorkBuddy 工作流](references/workbuddy.md)。 |
| Antigravity | 解压 `yf-PPT-Antigravity.zip` 到项目 `.agents/skills/yf-ppt` 或全局技能目录。见 [Antigravity 专属指南](references/antigravity.md)。 |
| 豆包工作电脑版 | 在「插件·技能·伙伴 → 技能 → 添加 → 上传技能」选择 `yf-PPT-Doubao.zip`。见 [豆包工作安装与运行](references/install.md#豆包工作)。 |

新工作台可以运行 `python "<技能目录>/scripts/setup_runtime.py" "<项目目录>"`。只验收 PPTX 时加 `--mode inspect`，新建可编辑 PPTX 时加 `--mode build`，电影级改版时加 `--mode cinematic`。默认模式也会准备原模板引擎。之后使用初始化输出的 Python。 [首次使用与依赖](references/install.md#一次初始化)

可以说「用 yf-PPT 做动态小组汇报，用圆窗串联章节，最后两页提炼结论和下一步」。原模板改稿时同时提供源 `.pptx` 和要修改的页码。

## 出稿和升级

- 常规项目运行 `python "<技能目录>/scripts/build.py" first-draft "<项目目录>"`。有一处换页缺少实际运动的原生对象时，验收会指出相邻页。已导出的 PPTX 可以用 `scripts/verify_first_draft.py` 单独核验。
- 可用画幅包含 `16:9`、`4:3`、`3:4`、`9:16`、`1:1` 和自定义像素尺寸。竖屏图表可以直接使用实际画布上的像素坐标。
- 预览台用当前源码、素材、图表和备注确认可下载版本。看到待重新导出提示时，重新构建目标格式。旧项目的 `dist/` 里仍可手工打开上次成品。
- 承接同一份稿时保留 `yf-deck.json`、`web/` 和 `assets/`，换电脑后按需重新安装原字体。生图工具由各工作台提供，有已选封面和配图时可直接沿用。
- 可用 `python -X utf8 "<技能目录>/scripts/inspect_pptx.py" "改稿.pptx" --baseline "原稿.pptx" --allow-pages 2 5` 检查改动是否只涉及原稿第 2 和第 5 页。省去 `--allow-pages` 可查看全部差异，单独检查一份 PPTX 时也省去 `--baseline`。 [结构验收和页序约定](references/native-pptx.md#只读结构验收)
- 维护者可以从源码目录一键并发运行全量测试（自动路由 Playwright 并并发执行 Node 契约）：`python tests/run_all.py`（发布前必跑强门禁：`python tests/run_all.py --release-gate --runtime-python <path>`，强制零缺失依赖、零未调度、零跳过）。[发布验收与兼容范围](https://github.com/huaian1124/yf-ppt/releases/latest)会随版本更新。

## 许可与上游

本项目的新增工作流与脚本采用 [MIT](LICENSE)。[Oil Slide](https://github.com/oil-oil/oil-slide) 的内置脚本保留[上游许可](engine/LICENSE)。模板改稿使用初始化命令准备的 [PPT Master](https://github.com/hugohe3/ppt-master) 引擎。网页交付方式参考 [Frontend Slides](https://github.com/zarazhangrui/frontend-slides)。

逐页验收参考 Knowledge Cat PPT 的可编辑性报告，以及 Editable PPTX 对旧稿关系和母版的检查方式。 [Knowledge Cat PPT](https://github.com/gnipbao/knowledge-cat-ppt-skill) · [Editable PPTX](https://github.com/wuchichiumike/editable-pptx)
