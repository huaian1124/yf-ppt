# yf-PPT v4.12.0

## v4.12.0 原生 2K 镜窗推拉变焦（`<a:srcRect>`）× 电影导演级一键零手写编舞引擎

- **原生 2K 镜窗推拉变焦（`data-yf-lens="x,y,w,h"` → OOXML `<a:srcRect>`，双端同步）**：打通 `extract_slide_dom.js`、`html_to_pptx.py` 与 `deck_shell.js`，对标注 `data-yf-lens` 的 2K 实景豁免降采样与重栅格化，确保相邻页共享同一张原图 SHA-1 Blob 并直出原生 OOXML `crop_left/top/right/bottom`，在 PowerPoint 桌面实现 60fps 镜头推进/摇镜特写（离线 `deck.html` 同步 `1:1` 局部取景），同步新增第 23 套配方 **`macro-lens-zoom`**。
- **电影导演级一键全自动编舞引擎（`scripts/director_engine.py` + `build.py direct`）**：顶层 100% 纯标准库（兼容 `python -S`），内置 `flagship-launch`、`cinema-dark`、`ink-museum`、`executive-editorial` 4 套导演预设；用户只需一份极简 `brief.json`（可选原始图片目录，零图片自动调用 `procedural_art.py`），**零手写一行 HTML** 自动串联 `ink_blend.py` 前景抠图/零接缝溶边/天仪环生成与「3 层景深 → 2K 原生镜窗推近 → 0 黑闪纯光学淡入 → 画廊聚焦 → 极克制 2 字短词平移 → 旋环对比 → 0 黑闪静谧收官」全自动 8 页波浪编舞（55 组强门禁 `< 15s`，首稿入口稳守 `5,770 B <= 5,800 B`）。

## v4.11.0 字图穿插 3 层景深 × 原生 `byChar` 字符飞组 × 电影 2.39:1 宽银幕三配方

- **原生字符级平滑飞字重组（`morph-char` / `morph-word`，双端 0 黑闪）**：打通 `_slide_motion_emit.py`、`deck_shell.py`、`html_to_pptx.py`、`_motion_rules.py` 与 `verify_first_draft.py`，原生输出 `<p159:morph option="byChar"/>` / `option="byWord"`（老版回退 `<p:fade thruBlk="0"/>`）；离线 `deck.html`（`deck_shell.js`）同步支持 `morph-char` 逐字符 FLIP 飞移重组（非 `capture-mode` 零污染还原），将翻页从“单纯搬图”升级为 **「图动 + 字动 + 0 黑闪淡入淡出呼吸」** 三维多元编舞。
- **字图穿插 3 层视差景深与前景分层引擎（`scripts/ink_blend.py --mode subject-cutout`）**：新增第 6 模式 `subject-cutout`（顶层仍 100% 兼容 `python -S`），自动从纯净天幕/统一底色实景中提取抗锯齿前景建筑/山峰/静物剪影 RGBA，支撑 Z0 远景 + Z1 `168px` 原生可编辑巨字 + Z2 前景局部遮字的 3 层错速视差景深。
- **3 套全风格通用电影感配方（`scripts/_recipes_v411.py` + `scene_recipes.py`，总配方 19 → 22）**：新增 **`depth-sandwich-hero`（字图穿插 3 层景深封面/章节）**、**`kinetic-type-manifesto`（原生 `morph-char` 汉字飞字重组宣言页）** 与 **`cinematic-split-lens`（电影 2.39:1 宽银幕分镜切片页）**，21 套非 Tailwind 色板通用（54 组全量强门禁 `< 15s`，首稿入口稳守 `5,770 B <= 5,800 B`）。

## v4.10.0 零黑闪淡入淡出呼吸编舞、透明溶图羽化引擎与美术馆展陈三配方

- **零黑闪纯交叉淡化（`<p:fade thruBlk="0"/>`）与「平滑 ↔ 淡入淡出」呼吸编舞（`_slide_motion_emit.py` + `deck_shell.js` + `_motion_rules.py` + `scene_recipes.py`）**：将原生 OOXML 淡入淡出及 Morph 回退全部显式升级为 `<p:fade thruBlk="0"/>`（0 黑闪纯交叉淡化，优化 `refined: 480ms` / `cinematic: 640ms` 呼吸节拍）；离线 `deck.html` 同步支持 `data-pptx-rot` 实时旋转插值；新增纯标准库 `plan_morph_fade_rhythm` 在明暗极性反转、重锤幕封、连续 `>= 4` 页平滑与收官页自动穿插纯淡入淡出呼吸停顿，`verify_first_draft.py` 原生放行合理比例的呼吸淡化并拦截黑闪 `thruBlk="1"`。
- **零接缝透明溶图与天仪环素材引擎（`scripts/ink_blend.py`）**：顶层 100% 纯标准库（兼容 `python -S`），延迟导入 Pillow 提供 5 模式——`paper-strip`（宣纸浅底透明抽墨 + 高饱和印章保色 + 反预乘去灰雾 + 四边羽化 + 右下页码净区）、`dark-feather`（暗夜深底径向渐晕溶边）、`edge-feather`（通用柔边）、`soft-halo`（羽化月华光晕）与 `celestial-ring`（适配 `data-pptx-rot` 真旋转的缺口天仪金环），彻底根除图片叠加画布时的矩形贴纸接缝。
- **3 套美术馆展陈级画内 Morph 配方（`scripts/_recipes_v410.py` + `scene_recipes.py`，共 19 套）**：新增 **`ink-vertical-cover`（竖排书法海报封面 + 右幅透明羽化主画）**、**`tri-screen-gallery`（无框宋式三联屏风，3 幅 1:1 等比画屏天然承接下页画廊聚焦）** 与 **`moon-gate-medallion`（560px 圆形月洞门 + 同心旋转天仪环 + 左下预告圆徽章）**，21 套非 Tailwind 色板通用（53 组全量强门禁 `< 15s`，首稿入口 `5,770 B <= 5,800 B`）。

## v4.9.0 五百强高管汇报 × 旗舰发布会 Bento × 国赛金奖画面体系整合

- **3 类五百强与国赛权威原生可编辑图解（`scripts/_diagram_layouts_v49.py` + `native_diagrams.py`，共 13 类）**：100% 纯 Python 标准库 SVG（兼容 `python -S`）与 100% 原生可编辑 OOXML 形状（含 `<a:custGeom>` 建筑屋顶与五档矢量哈维球扇形，零位图光栅化），新增 **`strategy_house`（五百强战略屋：愿景顶盖 + 2–5 战略支柱 + 使能基座）**、**`quadrant`（二维战略象限图：4 象限 + 右上微染高亮 + 防碰撞竞品气泡）** 与 **`harvey_matrix`（五档矢量哈维球评估矩阵 + 我方优势列高亮）**。
- **3 套标志性视觉版式配方（`scripts/_recipes_v49.py` + `scene_recipes.py`，共 16 套）**：新增 **`flagship-bento-grid`（苹果/华为发布会级非对称 Bento Grid 总览页）**、**`mbb-executive-grid`（世界五百强/麦肯锡结论先行 Action Title + RAG 证据卡/双栏剖析 + 强制 `Source:` 出处页脚）** 与 **`harvey-matrix-compare`（五百强供应商评审 & 互联网+/挑战杯国赛金奖竞品“降维打击”矩阵页）**。
- **第 21 套零 Tailwind 策展色板 `executive-navy`**：纯白微冷画布 `#FAFBFD` + 董事会深海蓝 `#0F1F38` + 机构蓝 `#0B4F8A` + 焦铜 `#B85A1B`（正文对比度 `~15.5:1`，52 组全量强门禁 `< 15s`、首稿入口保持 `5,768 B <= 5,800 B` 零增长）。

## v4.8.0 多 Sheet Excel/CSV 一键整稿、企业品牌自动收敛闭环与 Playwright 并发限流提速

- **多 Sheet `.xlsx` / 多 `.csv` 一键直出整套数据汇报 PPTX（`scripts/data_deck.py` + `build.py data-deck`）**：100% 纯 Python 标准库（兼容 `python -S`，完整继承 8MB/32MB ZIP 炸弹与 XXE 防护），自动枚举多工作表 `.xlsx` 或数据目录内全部有效表格，逐表匹配原生图表或 10 类高阶原生图表（含 `sankey`/`radar`/`combo`/`heatmap`/`gantt`/`funnel`），100% 确定性零幻觉计算主指标与剖析要点，一键拼装「封面 + 逐表数据页 + 数据驱动行动收尾」标准可编译工程。
- **「企业品牌审计 → 确定性自动收敛」双向闭环（`auto_repair.py` × `brand_audit.py` + `build.py`）**：接入 `--brand-audit-json` 与 `first-draft --brand-spec <spec.json> --auto-repair`，严格按安全白名单幂等收敛未授权字体、越界非品牌色（自动替换为最小 CIELAB $\Delta E$ 最近推荐品牌色）与正文小字号（保护页脚、眉题与 `<script>`），联动 `--only-slides` 执行单轮增量重编并回写最新合规分。
- **`data-focus` 配方高阶图传参糖衣与 Playwright 并发池限流**：`scene_recipes.py` 原生兼容直接传入 `advanced_charts`/`charts` 列表、`points` 简写与 `atmosphere` 别名；`tests/run_all.py` 新增 `--pw-workers`（默认 `3`）对无头 Chromium 作业实施独立信号量限流，显著降低多浏览器并发冷启争抢（51 组全量强门禁零跳过、首稿继续稳守 `5,768 B <= 5,800 B`）。

## v4.7.0 十全高阶原生图表（桑基/雷达）、企业品牌规范审计器、WPS/60fps 真机探针与门禁 2× 提速

- **高阶原生图表扩至 10 类 + CSV/XLSX 联动（`scripts/_adv_charts_v47.py` + `data_to_chart.py`）**：顶层 100% 纯标准库（兼容 `python -S`），新增 **`sankey`（桑基流向图）**（2–4 层 Kahn 拓扑分层与环路拦截、重心排序降交叉、三次贝塞尔等宽流向带直出 PPTX 原生 `<a:custGeom><a:cubicBezTo>` 矢量形状）与 **`radar`（多维雷达对比图）**（3–8 维同心网、1–3 组低饱和半透明对比多边形与象限防撞外圈标签）；`data_to_chart.py` 同步支持 `.csv`/`.xlsx` 自动识别并一键直出 `sankey`/`radar`。
- **企业品牌规范 JSON 自动审计器（`scripts/brand_audit.py` + `build.py brand-audit`）**：100% 纯标准库直读 `.pptx` OOXML（含 ZIP 炸弹与 XXE 防护），按 `brand-spec.json` 自动审计 4 轴企业合规——授权字体白名单（含 `theme1.xml` 主题字解析）、品牌色板（CIELAB $\Delta E_{76}$ 容差 + 低彩度中性色放行与最近品牌色推荐）、LOGO 保留禁区/安全边距（144 DPI 精确判定）与正文字号红线（`>=14pt`），输出 `0–100` 合规分与违规页清单，并支持 `--init-spec <palette>` 一键导出规范模板。
- **桌面 `F5` 真机放映探针补齐 WPS 与 60/120fps 高刷通道（`scripts/playback_probe.py`）**：升级 `probe_playback()` 与 `live` 子命令支持 `--host auto|powerpoint|wps`（新增 `KWPP.Application` 进程安全隔离）与 `--capture auto|ddagrab|gdigrab`（探测 Windows Desktop Duplication `ddagrab` GPU 零拷贝高刷采集并支持失败自动降级 `gdigrab`）。
- **根治门禁 10s 隐形长尾**：修复 `verify_deck.py:render_pptx_to_pngs` 透传 `find_soffice`/`sys.platform` 后，消除单测意外冷启动真实 `soffice.exe` 的 10.24s 拖尾（`test_v300_wave3_stage_verify` 由 `10.24s` 降至 `0.86s`），50 组 281 项 `--release-gate` 全绿（`0 skipped`），首稿入口继续稳守 `5,768 B <= 5,800 B`。

## v4.6.0 Apple/Linear 级克制动效、触感 UI 表面与程序化大师视觉底图引擎

- **6 组零依赖高克制光影微交互与触感 UI 原语（`engine/assets/deck_shell.css` + `deck_shell.js`）**：提炼自 `Libraries.dev` / `Motion Primitives` / `React Bits` / `Aceternity UI` / `Cult UI` / `Animate UI` 的核心高审美密码（舍弃廉价 RGB 霓虹与重度框架），新增 `data-yf-fx="blur-reveal|metal-sheen|odometer|pixel-reveal"`、`.yf-border-beam`（1px 沿边主题色窄流光）、`.yf-spotlight`（鼠标柔和径向聚光）、`.yf-edge-aurora`（底缘 24% 限域极光）、`.yf-texture-card`（双层同心 1px 顶光卡片）与 `<canvas data-yf-orb="monochrome">`（纯单色 3D 球面点阵）；全部尊重 `prefers-reduced-motion` 并在 `capture-mode`/打印态自动锁定 100% 清晰终态，确保 PPTX 与 PDF 零破损。
- **程序化大师底图与概念视觉引擎（`scripts/procedural_art.py`）**：顶层 100% 纯标准库（通过 `python -S`），内置 `thinking-orb`（3D Fibonacci 单色点阵球）、`liquid-metal`（液态镀铬折面）、`edge-aurora`（限域底缘极光）、`precision-grid`（建筑发丝点阵光束）与 `clay-totem`（温润漫反射黏土图腾）5 套风格，一键直出无限清晰矢量 SVG（兼容 PowerPoint `<asvg:svgBlip>`）与可选真 2K `2560×1440` PNG，全部自动绑定 20 套非 Tailwind 策展色板并严守 Quiet-Zone 安全落字区。
- **第 20 套色板 `matte-graphite` 与第 13 套配方 `linear-kinetic-hero`**：新增 `#141414` 哑光深炭灰 + 冷银镀铬高光策展色板与对应动效配方（无外图时自动内联程序化矢量主视觉，串联镀铬扫光大标、柔焦副标与 1px 流光指标胶囊），首稿入口继续稳守 `5,768 B <= 5,800 B`。

## v4.5.0 确定性「诊断 → 自动微修」闭环与 `html_to_pptx.py` 二次架构瘦身

- **确定性诊断自动微修闭环（`scripts/auto_repair.py` + `build.py repair` / `--auto-repair`）**：100% 纯 Python 标准库（兼容 `python -S`），直接消费 `deck.first-draft.json` 与 `visual-audit.json`，对 `num-unit-split`（数字单位换行撕裂）、`cjk-widow`（标题显式 `<br>` 孤字）、`pixel_fail`（压图/渐晕实测对比度不足）与可选受控溢字缩排执行幂等白名单微修（严禁改写事实文案，字号底线硬锁 `>= 28px`/14pt，歧义项保守跳过标记 `skipped_manual`），并自动联动 `--only-slides` 局部重编与前后缺陷对照。
- **全仓最大文件 `engine/scripts/html_to_pptx.py` 结构瘦身（`-35.3%`）**：由 3,807 行精简至 2,465 行，拆出高内聚子模块 `_slide_motion_emit.py`（`<p:transition>` / `<p:timing>` 发射器）与 `_manifest_audit.py`（Manifest 校验、资产解析与已编译 PPTX 审计），主模块 100% 保持符号重导出零破坏兼容；同步校准 `SKILL.md` 与 `v3-pro-guide.md` 计数（19 色板 / 8 类高阶图 / 12 套配方），首稿入口仍稳守 `5,768 B <= 5,800 B`。

## v4.4.0 桌面 F5 真机放映帧率探针与 `verify_deck.py` 三模块架构解耦

- **桌面 `F5` 真机放映帧率与黑闪/掉帧探针（`scripts/playback_probe.py`）**：100% 纯 Python 标准库（兼容 `python -S`），支持 Windows 桌面无侵入驱动 `PowerPoint.Application` 全屏放映 + `ffmpeg gdigrab` 录屏（`live`）与离线灰度流逐帧分析（`analyze`），实测有效动态 FPS、掉帧占比、黑闪/白闪帧数与各段翻页耗时并可原子回写 `deck.first-draft.json` 的 `playback_telemetry`（无桌面环境诚实返回 `status="unmeasured"`，严禁编造帧率）。
- **全仓最大文件 `engine/scripts/verify_deck.py` 架构瘦身解耦（`-44.3%`）**：由 3,961 行精简至 2,205 行，按职责拆出 `_verify_contrast.py`（WCAG 局部对比度与卡片包含审计）、`_verify_pptx_audit.py`（PPTX 渲染与结构对齐审计）、`_verify_fidelity.py`（CIE76 色差、拼图对比与参考图保真度评估），主模块 100% 保持原符号重导出零破坏兼容。

## v4.3.0 E 键改字真回写闭环、纯标准库 CSV/XLSX 直出图表、8 类高阶图与 12 套场景配方

- **离线网页 `E` 键改字真回写闭环（`build.py --apply-edits` / `scripts/apply_text_edits.py`）**：100% 纯标准库兼容 `python -S`，按稳定 `slide_id` 定位源分片，仅替换 HTML 标签外文本节点（含 HTML 实体解码、歧义拦截、失败零污染原子写盘与 `yf-deck.json` 标题同步），自动联动 `--only-slides` 局部重编 PPTX/HTML/PDF。
- **`.csv` / `.xlsx` 纯标准库直出图表（`scripts/data_to_chart.py`）**：零 `pandas`/`openpyxl` 依赖，内置 `.xlsx` 8MB/32MB ZIP 炸弹与 XXE 防护，自动解析共享字符串与工作表并按数据特征智能路由至 10 类原生/高阶图表规格与 `data-yf-value` 绑定摘要。
- **高阶原生图表扩至 8 类（`scripts/_adv_charts_v43.py`）**：新增 `gantt`（项目里程碑甘特路线图：等距刻度、进度条、菱形节点与当前基准虚线）与 `funnel`（转化漏斗图：幂律连续收敛梯形、千分位直标与左右引导线），双端纯标准库 SVG + 原生可编辑 PPTX。
- **场景配方扩至 12 套 + 模块拆解 + OMML 花体公式根治**：将扩展配方拆出至 `scripts/_recipes_extended.py`（保持全符号兼容），新增 `dual-visual-compare`（双图装裱方案对照评审）与 `academic-paper-defense`（严格 Booktabs 零竖线无内横线三线表 + 左侧原生 OMML 公式）；`native_math_code.py` 新增 `\mathcal`/`\mathbb` 花体与自适应单行字号；LPT 调度优化后 46 组 259 项强门禁提速至 `< 10s`。

## v4.2.0 三格式原子交付、多源长文档直入、瑞士网格双配方与 JSON 无损模板直填

- **三格式原子交付（`build.py first-draft --pdf` / `export --pdf`）**：零额外依赖复用现有无头 Chromium，同步原子产出可编辑 `deck.pptx`、单文件离线 `deck.html` 与印刷级 `deck.pdf`（精确画布尺寸、零尾空白页、打印态自动隐藏控场与批注浮层）。
- **多源长文档直入大纲引擎（`build.py ingest` / `scripts/ingest_doc.py`）**：`.md` / `.txt` / `.docx` 100% 纯标准库（内置 DOCX 8MB/32MB ZIP 炸弹与 XXE 硬防护，`.pdf` 延迟导入 `pymupdf`），自动提取标题、清洗量化指标标签、解析 Markdown/DOCX 表格反哺对比要点与原生流程图解，一键生成兼容 `scene_recipes.scaffold_deck` 的可编译工程。
- **瑞士国际主义高对比氛围与双配方（`palette.py` + `scene_recipes.py`）**：新增第 19 套非 Tailwind 策展色板 `swiss-grid`（`#F7F7F5` 纸白 + `#111111` 墨黑 + `#002FA7` 克莱因蓝），版式配方扩至 **10 套 / 5 氛围**（新增 `swiss-data-poster` 瑞士大字报数据页与 `swiss-split-grid` 42/58 非对称分栏页），并同步优化 `editorial-push` 无图导读栏与 `finale-fade` 浅色氛围对比度。
- **JSON 原位无损占位符模板直填器（`scripts/fill_pptx_placeholders.py`）**：顶部纯标准库兼容 `python -S`，`inspect` 自动跳过隐藏页与空文本装饰图形，`fill` 仅修改 `<a:t>` 并深拷贝 `<a:pPr>`/`<a:rPr>`/`<a:ea>`，完整保留原母版字体、配色与 `<p:timing>` 动画且严禁覆盖源文件。

## v4.1.0 封面风格盲选台、CleanShot X 式截图保真装裱与舞台控场终极版

- **封面风格盲选台（`build.py style-preview` / `scripts/style_preview.py`）**：100% 纯标准库（兼容 `python -S`），动笔出全稿前 1 秒生成单文件 2×2 风格对照板（`暮色映画` / `暖宣墨韵` / `银雾澄光` / `瑞士网格`），支持鼠标点选或数字键 `1`–`4` 切换，底部决策栏一键复制或导出 `style-choice.json`，定调后再出全稿避免返工。
- **CleanShot X 式程序化截图保真装裱器（`scripts/frame_screenshot.py`）**：零 AI 幻觉重画，支持 5 种画幅（`16:9`/`16:10`/`4:3`/`1:1`/`21:9`）、5 套程序化托底画布（`paper`/`mist`/`dusk`/`obsidian`/`swiss-grid`）、严格等比无裁切装裱、2× 超采样圆角、出版级多层接触柔影、极简三点窗口顶栏（`--browser-bar`）及归一化局部高斯模糊脱敏（`--redact x,y,w,h`）。
- **离线 `deck.html` `E` 键原地直改 + 舞台控场四件套 + `data-slide-id` 稳定绑定**：`deck_shell.py` 与 `build.py` 为每页写入稳定 `data-slide-id` 彻底防止调页序串页；`deck.html` 新增 `E` 键原地直改文案（导出 `text-edits.json`，`review_notes.py` 与 `build.py --review-notes` 原生兼容增量重编）、`Esc` 九宫格总览跳页、`B`/`W` 观众屏黑白屏与 `L` 键红点激光笔。

## v4.0.0 架构瘦身解耦、共享槽位基座与离线网页 `C` 键交互批注闭环

- **离线 `deck.html` `C` 键交互框选批注 → `--review-notes` 局部增量重编**：在 `dist/deck.html` 按 `C` 键进入批注模式（`Esc` 退出，`capture-mode` 与打印态自动隐藏，底部翻页胶囊自动居中防撞页码），支持鼠标拖拽框选问题区域、录入中文意见、`localStorage` 持久保存与一键导出 `review-notes.json`（归一化 `bbox_pct` + 目标页清单）；新增纯标准库 `scripts/review_notes.py`（兼容 `python -S`）并在 `build.py first-draft --review-notes review-notes.json` 中自动合并目标页至 `--only-slides` 局部重编。
- **`deck_shell.py` 前后端分离瘦身 50.6%**：将原先内嵌于 Python `f"""` 字符串中的 1,400+ 行 CSS/JS 抽离为独立资产 `engine/assets/deck_shell.css` 与 `engine/assets/deck_shell.js`（构建时仍全量内联为单文件离线 `deck.html`，原生支持 `node --check` 静态检查，彻底告别双反斜杠转义暗坑），`deck_shell.py` 从 2,691 行降至 1,330 行。
- **核心巨模块外科拆解与零破坏重导出**：`engine/scripts/html_to_pptx.py`（5,017 → 3,807 行）拆出 `_media_emit.py` / `_font_map.py` / `_box_table_emit.py`；`scripts/verify_first_draft.py`（1,515 → 1,120 行）拆出 `_motion_rules.py` / `_craft_rules.py`；全部既有公共与测试符号保持原位重导出，零破坏升级。
- **统一纯标准库 HTML 槽位基座（`scripts/_html_slots.py`）**：消除 `chart_delivery` / `advanced_charts` / `native_diagrams` / `native_math_code` / `fill_template` 中 5 份重复手写 `HTMLParser` 槽位替换器与 `_source_pos()`，统一兼容 Python 3.14 与自闭合标签展开。

## v3.3.0 双端极性一致、多母版官方模板直注、旧 PPT 一键翻新与双轴/热力图表

- **官方 `.pptx` 多版式母版智能路由**：`scripts/ooxml_theme.py` 自动识别外部模板中 `cover` / `section` / `content` / `blank` / `finale` 全部母版版式并为每个版式独立计算 `safe_box_px` 禁区；`html_to_pptx.py` 与 `build.py` 按每页 `role` 或显式 `layout` 精准绑定母版，同时自动清理未填充的空占位框、完整保留校徽/企业 LOGO 与页码占位。
- **旧丑 PPT → 中式高审美纯 Morph 一键翻新（`scripts/redesign_pptx.py`）**：只读解析源 `.pptx`（自动跳过隐藏页，无损保留标题、要点、量化指标、原生图表数值、原生表格与演讲备注），智能映射 `scene_recipes.py` 的 8 套中式高审美配方与 4 大氛围色板，生成可直接交付 `build.py first-draft` 编译的纯 Morph 工程目录。
- **2 类汇报高频高阶原生图表（共 6 类）**：新增 `scripts/_adv_charts_v33.py`（纯标准库 SVG 预览兼容 `python -S` + 原生可编辑 PPTX 发射），支持 `combo`（冷蓝柱+暖金线双轴组合图，带表面色胶囊衬底防碰撞标签）与 `heatmap`（低饱和连续单色阶原生可编辑表格热力矩阵，自动禁用 PowerPoint 默认条纹并按真实相对亮度切换黑/白字）。
- **HTML/PPTX 双端逐页色板同步与 `--visual-audit` 一键闭环**：`build.py` 统一将逐页深浅极性色板透传至 HTML 预览端（图解/高阶图表/公式代码）与 PPTX 端，彻底消除深浅混排对比度撕裂；`com_renderer.py` 补齐独立 CLI，`build.py first-draft --visual-audit` 一键串联 COM 实机导图与真像素 WCAG 对比度审计。

## v3.2.0 8 套中式高审美配方引擎、压图真像素对比度与极速门禁

- **8 套中式高审美配方与一键脚手架（`build.py scaffold`）**：新增 100% 纯标准库模块 `scripts/scene_recipes.py`（兼容 `python -S`），将经实机验证的 8 套零套娃版式配方（`cover-dusk-push` / `editorial-push` / `xuan-rail-editorial` / `mist-gallery-focus` / `obsidian-arc-kpi` / `asym-compare` / `data-focus` / `finale-fade`）与纯 Morph 跨页锚点自动编排封装为声明式 `plan.json` 脚手架，支持动态标题线距、防折行眉题、统一页码、无外图纯 CSS 光影降级，并透传原生图表、10 类图解与 OMML 公式。
- **压图/渐晕局部真像素 WCAG 对比度实测**：新增 `scripts/pixel_contrast.py` 并集成至 `scripts/aesthetic_audit.py --report --pptx`，直接对 COM/Playwright 渲染 PNG 采样文本框局部真实背景像素并计算 WCAG 2.x 对比度，自动把静态 `manual_review` 升级为 `pixel_pass` / `pixel_fail` 实测证据。
- **微软 PowerPoint 桌面真机 OMML 与深浅混排根治**：修复 `<a:p>` 内外包 `<mc:AlternateContent>` 导致桌面 PowerPoint 将原生 OMML 数学公式渲染成空白的历史暗坑（改为直挂 `<a14:m>` + `<m:oMathParaPr>` + `<a:endParaRPr>`）；`build.py` 新增单页氛围/极性自适应色板解析，彻底解决深色主稿穿插浅色页时原生图表/图解文字隐身问题；优化 `layers` 图解标题间距、胶囊宽度与 `tag` 展示。
- **门禁提速 2.5 倍与日常极速分级**：`verify_deck.py:capture_html_slides` 支持复传 Chromium 实例，`test_morph` / `test_cinematic` 迁移至进程内调用，全量 `--release-gate`（41 组 239 项）从 `14.8s` 压至 **`~6s`**；`tests/run_all.py` 新增 `--fast` 与 `--changed` 增量路由（与 `--release-gate` 互斥保护）。

## v3.1.0 中式高审美氛围、纯 Morph 空间运镜与 Windows 实机字体根治

- **5 套纯 Morph 空间运镜手法（零廉价系统预设）**：彻底放弃花哨老土的 PowerPoint 预设翻页，改以 100% 原生 Morph 空间锚点建立 `scene-push`（全幅推镜）、`rail-glide`（顶部进度导轨滑移）、`gallery-focus`（对称展台 C 位聚焦）、`arc-dial`（贴边半圆弧精密表盘）与 `cinema-open`（电影画幅拉幕）5 套高克制空间运镜，并补齐离线网页 FLIP 旋转角插值。见[空间运镜指南](references/spatial-morph.md)与[原生翻页库](references/page-turns.md)。
- **4 套中式高审美氛围色板与去套娃排版原语**：新增 `obsidian-silver`（黑银发布会）、`xuan-paper`（宣纸朱砂）、`apple-mist`（苹果银雾）与 `cinema-dusk`（暮色电影感），策展零 Tailwind 色板增至 **18 套**（全部 WCAG AA）；`deck_shell` 内置大字阶梯、发丝细线、朱红印章与单向渐隐遮罩原语；`visual_framing` 新增 `diamond` 与满包围盒贴边 `<a:arcTo>` 半圆裁切 `semicircle-left/right`。
- **7 项非阻断审美工艺自检**：新增字号层级偏平、中/西文分治字体族偏杂、随机高饱和强调色、卡片套娃、拥挤留白（`verify_first_draft.py`）、全篇同骨架（`deck_rhythm.py`）与 AI 霓虹塑料感预警（`aesthetic_audit.py`），零误伤极简高审美页。
- **3 项 Windows PowerPoint 真机渲染根治**：修复 `_has_local_font_hint` 把 `Noto Sans CJK SC` 误命中 `notosansscvf` 导致 Windows PowerPoint 中文掉回 `SimSun` 的历史暗坑，直出真 `Noto Serif SC` + `Noto Sans SC`；豁免带 `data-morph-id` 的全幅推镜大图免被视口裁缩；修正贴边半圆弧方向与满盒贴边对齐。

## v3.0.0 出版级视觉、官方母版直注与真机闭环

- **官方 `.pptx` 模板直注与真 OOXML 主题**：`build.py first-draft --template <official.pptx>` 原生继承学校/企业母版 LOGO、页眉、页脚与色板；新建稿自动写入 `ppt/theme/theme1.xml`（含 `<a:ea>`/`<a:latin>` 字体方案与色板）；内置 **14 套**非 Tailwind 策展色板与单色/参考图 OKLCH 设计系统（`extract_palette.py --seed-hex`）。
- **光学微排版与整稿节奏体检**：新增 W3C `clreq` 中文避头尾与防孤字审计（`scripts/typography.py`）、展示级大字光学负字距（`≥32pt`/`≥48pt`），以及整稿版式熵与节奏体检（`scripts/deck_rhythm.py`），全部以非阻断审阅建议输出。
- **高阶出版图表、10 类原生图解、OMML 公式与语法高亮代码**：新增 4 种高阶图表（`slope`/`dumbbell`/`waterfall`/`small_multiples` + 终值防撞算法）；原生可编辑图解由 4 类扩至 **10 类**（新增 `architecture`/`funnel`/`cycle`/`tree`/`hub_spoke`/`swimlane`）；新增纯标准库 LaTeX→原生 OOXML `<m:oMath>` 数学公式、多语言语法高亮代码块、`<a href>` 原生超链接，以及 Quiet-Zone 主体安全区、6 种原生矢量裁切蒙版（`data-yf-crop`）与多段平滑渐晕。
- **双屏演讲台、步进揭露与真机验真闭环**：支持 `data-yf-step` 双端同步点击步进（PPTX 原生 `<p:timing>` `clickEffect` + 网页交互）；`deck.html` 内置双屏同步演讲台（`S` 键，`BroadcastChannel` 隔离防回环）与审阅浮层（`G` 灰度/`R` 网格/`M` 动效）；新增结构化讲稿与离线打印讲义（`scripts/handout.py`）、Windows 本机 PowerPoint/WPS COM 无头导图通道（`verify_deck.py --render-backend auto`）、`--only-slides` 带全局/单页指纹的增量重建，以及坏页局部特写拼图（`scripts/defect_crops.py`）。见[v3 进阶指南](references/v3-pro-guide.md)。
- **极致首稿低 Token 预算**：常规首稿必读入口（`SKILL.md + references/first-draft.md`）进一步压低至 **5.77 KB**（`< 5.8 KB`），全量强门禁测试 `< 15s`（零跳过），纯网页路径保持零第三方依赖兼容 `python -S`。

## v2.20.0 单一坐标源、矢量直出与原生图解

- **DOM Slot 单一坐标源与 6 套非对称版式**：`charts[]`、`diagrams[]` 与 `motion_layers[]`（含 `page_turn`）可省略手写 `box`，直接对齐 Chromium 实测 DOM 槽位；`deck_shell` 内置 `.layout-asym` / `.layout-focus-top` / `.layout-bento` / `.layout-compare` / `.layout-timeline` / `.layout-pocket` 6 套零强制网格骨架。见[版式与原生图解](references/diagrams-and-layouts.md)。
- **矢量保真升级**：单层简单 CSS `linear-gradient(...)` 直出原生 OOXML `<a:gradFill>` 形状（零位图）；内联 `<svg>` 升级为 `<asvg:svgBlip>` + PNG 双轨嵌入，现代 Office/WPS 放大无限清晰且旧版无损回退。
- **4 种原生可编辑结构图解**：新增 `scripts/native_diagrams.py`（`flow`/`layers`/`matrix`/`timeline`），离线网页自动渲染 SVG 预览、PPTX 同位生成原生可编辑形状与连接线。
- **重叠与遮字门禁**：`verify_first_draft` 新增 `quality.layout_overlaps`，精准提示独立文本框部分重叠（`text-partial-overlap`）及前景填充 `page_turn(z="front")` 遮字（`turn-occludes-text`，放行镂空框线）。

## v2.19.0 原生翻页库

新增[原生翻页库](references/page-turns.md)。用目标页的 `motion_layers` 选择 16 个可编辑动作，或按 7 类场景自动选择。单独列出图片变焦和位移页对。[下载正式版](https://github.com/huaian1124/yf-ppt/releases/tag/v2.19.0)。

## v2.18.0 柔和转场

首稿根据主体四边位移、尺度差、旋转短弧与裁剪估算时长。显式时长仍优先。检查报告会提示跨屏移动、缩放过大、底色反转和时长偏短，列出需要回看的页对。网页预览采用交叠淡化，减少换图首帧跳变。见[分镜与对照](references/native-motion.md#从参考到分镜)。

v2.18.0 已包含 v2.17.0 项目版的双折线贴轴标签修复和转场重复检查。

## v2.17.0 项目版

未指定时长的原生联动按移动幅度调速。首稿报告逐对标出主对象、动作、方向、位移及连续换图。双折线指定轴界后默认逐点排布，贴近同一轴界的两个读数向内错开。可显式指定 `keep` 保留原排法。

制作、修改和验收可编辑演示文稿。先确定听众看完要做的决定，再从材料选择图表、算式、原话或实物。保留原模板和局部修改范围。

## v2.16.0 的变化

- **出版级原生图表与多系列色阶。** 原生图表采用 FT / Tufte 骨架：隐去多余数值轴竖线、`0.5pt` 极淡虚线水平网格、图例置顶释放绘图区、折线铆钉白边数据点、面积图纵向渐变衰减并补齐 `<a:ea>` 中文字体；支持 `highlight_series` 聚焦主系列、其余退为低饱和灰。
- **Booktabs 三线读数表与 10 套策展色板。** `add_reading_table` 升级为零竖线出版三线表（首列左对齐、数值列右对齐等宽并锁 `<a:ea>`）；新增 `swiss-stone`（瑞士暖石×朱砂）、`ft-salmon`（金融时报新闻纸×牛津青）与 `midnight-sage`（深邃博物夜绿×香槟铜）共 10 套色板及跨色相 `chart_series` 数据色阶。
- **空间模数、中英分治字距与尾页微精工。** `deck_shell` 注入 8px 空间模数、中英分治字距、暗底随境微染与 1px 顶部受光细边，以及 4 个零强制按需出版组件（`.editorial-table`/`.metric-strip`/`.editorial-quote`/`.equation-row`）；尾页补充暗底顶光边与答辩数值/单位同基线级联。
- **完整继承 v2.15.2 极简低 Token 与严苛核验。** 常规首稿仅读 `SKILL.md` + `first-draft.md`（约 6.1 KB），保留改数过时复查、透明文字精确核对与快速灰度审计。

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
| DeepSeek Harness | 用 `dsh-yf-ppt-4.6.0.tgz` 安装到目标 Profile，也可将通用 ZIP 解压到技能目录。见 [Harness 工作流](references/deepseek-harness.md)。 |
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
