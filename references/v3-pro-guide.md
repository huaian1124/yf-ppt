# yf-PPT v3.0 专业增强指南（按需查阅）

本文档承接 v3.0 进阶能力，保持常规首稿入口极简；仅在需要下列能力时按节查阅。

## 1. 21 套策展色板与单图/单色 OKLCH 设计系统

- `scripts/motion_kit/palette.py` 内置 **21 套**非 Tailwind 策展色板：在 v4.6.0 新增 `matte-graphite` 后，v4.9.0 新增第 21 套五百强董事会深蓝色板 `executive-navy`（`#FAFBFD` 纯白微冷底 + `#0F1F38` 深海蓝主墨 + `#0B4F8A` 机构蓝强调 + `#B85A1B` 节制焦铜）。
- 从参考图或单枚品牌主色一键生成色盲友好、零 Tailwind 且双向 WCAG 达标的 `web/theme.json`：

```powershell
python -X utf8 "<skill>/scripts/extract_palette.py" --seed-hex "#1D4E89" --polarity light --out "<deck>/web/theme.json" --compact
```

## 2. 真 OOXML 主题与官方 `.pptx` 模板直注

- **新稿自动写入规范主题**：默认导出自动生成 `ppt/theme/theme1.xml`（`clrScheme` + `<a:ea>`/`<a:latin>` `fontScheme`），在 PowerPoint 中改主题色可联动。
- **官方多母版直注与智能路由（v3.3.0）**：将学校/企业多版式 `.pptx` 模板直接传给 `build.py first-draft`（或在 `yf-deck.json` 写 `"template": "assets/official.pptx"`），按每页 `role`（`cover`/`section`/`content`/`finale`/`blank`）或显式 `layout` 自动路由对应母版，保留原母版 LOGO、页眉、页脚与主题并清理未填充占位框：

```powershell
& $py -X utf8 "<skill>/scripts/build.py" first-draft "<deck>" --template "<official.pptx>"
```

- 也可先只读解析模板各版式的安全区与角色映射：调用 `scripts/ooxml_theme.py:inspect_template_master(path)` 获取与引擎一致的 144 DPI 逐布局 `safe_box_px`、`layout_roles`、`reserved_zones` 与可直接复用的 `theme_json`。
- **旧丑 PPT 一键中式高审美翻新（v3.3.0）**：运行 `python -X utf8 "<skill>/scripts/redesign_pptx.py" "<old.pptx>" --out "<new_deck>" --atmosphere auto --compact`，只读抽取原稿标题、要点、备注、表格与原生图表数值，自动映射至无框场景配方（现已扩至 12 套）与纯 Morph 工程（绝不修改源稿）。

## 3. W3C `clreq` 光学微排版与整稿节奏体检

- `scripts/verify_first_draft.py` 在 `quality` 中自动附加两项**非阻断**审阅报告（绝不按固定卡片数/色数机械扣分）：
  - `quality.typography_notes`：检出中文标题末行孤字（`cjk-widow`）、数字与单位换行撕裂（`num-unit-split`）、行首避头标点（`clreq-line-start-punct`）与中英紧贴。
  - `quality.deck_rhythm`：统计全稿版型分布与密度曲线，提示连续高密度纯文字堆砌或重心单侧长连漂移。
- 编译器在 `≥32pt`（`64px`，`-10/-15`）与 `≥48pt`（`96px`，`-20/-25`）大标题未设自定义字距时自动施加克制光学负字距；HTML 端可用 `.yf-nowrap` 或 `scripts/typography.py:apply_cjk_optical_breaks` 保护数字与单位不断行。

## 4. 杂志级图文构图与矢量裁切（`scripts/visual_framing.py`）

- **焦点避让（Quiet Zone）**：调用 `detect_quiet_zone(img)` 自动推荐最佳文字口袋（`left`/`right`/`top`/`bottom`）、推荐字色与非线性缓动渐晕 `scrim_css`。
- **原生矢量裁切**：在 `<img>` 上添加 `data-yf-crop="rounded|arch|capsule|diagonal-left|diagonal-right|circle"`，导出 PPTX 自动写入原生 OOXML 矢量蒙版（PowerPoint 内可双击调框）。
- **文本超链接**：HTML `<a href="https://...">` 自动编译为 PPTX 原生可点击超链接（拦截 `javascript:` 等不安全协议）。

## 5. 高阶出版图表、10 类原生图解、原生公式与代码

- **8 类高阶图表（`slides[].advanced_charts[]`）**：`slope`（斜坡图）、`dumbbell`（哑铃图）、`waterfall`（瀑布桥图）、`small_multiples`（小多图共享刻度网格）、`combo`（原生柱状+折线双轴组合图，v3.3.0）、`heatmap`（原生低饱和热力评分矩阵，v3.3.0）、`gantt`（项目里程碑甘特路线图，v4.3.0）与 `funnel`（幂律收敛转化漏斗图，v4.3.0），均配网页 SVG / PPTX 原生双端同步与逐页极性自适应色板。
- **13 类原生图解（`slides[].diagrams[]`）**：在 `flow`/`layers`/`matrix`/`timeline` 外含 `architecture`、`funnel`、`cycle`、`tree`、`hub_spoke`、`swimlane`，以及 v4.9.0 新增 **`strategy_house`（五百强战略屋）**、**`quadrant`（二维战略象限）**、**`harvey_matrix`（五档矢量哈维球评估矩阵）**，全数支持纯标准库 SVG 与原生可编辑 OOXML 双端直出；`scene_recipes.py` 扩至 **16 套配方**（新增 `flagship-bento-grid`、`mbb-executive-grid`、`harvey-matrix-compare`）。
- **原生 OMML 公式与多 Run 高亮代码（`slides[].math_blocks[]` / `slides[].code_blocks[]`）**：零 TeXLive 依赖，常见 LaTeX 语法直出可双击编辑 `<m:oMath>`；代码块编译为单文本框多 `<a:r>` 彩色等宽可复制代码，支持 `data-yf-math` / `data-yf-code` DOM 槽位对齐。

## 6. 原生点击步进、双屏演讲台、真机 COM 导图与增量构建

- **原生点击步进**：在 HTML 元素标注 `data-yf-step="1..N"`，网页端与 PPTX 同步生成按序点击揭露（OOXML `<p:timing>` `clickEffect`），静态与打印终态 100% 完整可见。
- **离线双屏演讲台与审阅快捷键（`dist/deck.html`）**：`S` 键开演讲者视图（`BroadcastChannel` 双屏同步 + 结构化讲稿/Q&A + 配速倒计时），`G` 键灰度审视层级，`R` 键 12 栏/8px 网格标尺，`M` 键透传本页转场/翻页/Morph 锚点。
- **结构化讲稿与讲义导出**：`slides[].notes` 支持 `{"talk","duration_sec","cue","qa"}`，运行 `scripts/handout.py "<deck>" --render-dir "<shots>"` 生成独立可打印讲义 HTML。
- **Windows 真机 COM 导图、交互批注与增量重建**：`scripts/com_renderer.py` 支持独立命令行导图，`build.py first-draft --visual-audit` 可一键串联 COM 导图与压图真像素对比度实测；`verify_deck.py --render-backend auto|powerpoint|wps|libreoffice` 自动探测本机 PowerPoint/WPS COM 无头导图并安全回退 LibreOffice；离线 `deck.html` 支持 `C` 键框选批注导出 `review-notes.json`、`E` 键原地直改文案导出 `text-edits.json`（均交由 `build.py first-draft "<deck>" --review-notes <json>` 增量重编，按稳定 `data-slide-id` 绑定防串页），以及 `Esc` 宫格总览、`B`/`W` 黑白屏、`L` 激光笔舞台控场；`scripts/defect_crops.py "<shots>" --report dist/deck.first-draft.json` 生成坏页特写拼图；维护者日常开发可用 `tests/run_all.py --changed` / `--fast` 极速回归，发版前跑一次 `--release-gate`。
- **封面风格盲选台与 CleanShot X 式截图保真装裱（`v4.1`）**：动笔出全稿前可用 `build.py style-preview "<deck>" --title "..." --points "要点1|要点2|要点3"` 生成单文件 4 风格对照样片板（暮色映画/暖宣墨韵/银雾澄光/瑞士网格），点选定调后再出全稿；用户提供软件界面、Dashboard 或代码截图时，优先用 `scripts/frame_screenshot.py input.png --out framed.png --ratio 16:10 --backdrop swiss-grid --browser-bar --redact x,y,w,h` 做程序化无裁切托底装裱与局部模糊脱敏，绝不让 AI 重画篡改 UI 文字。
- **三格式一键导出、长文档直入、瑞士网格双配方与 JSON 无损模板直填（`v4.2`）**：`build.py first-draft "<deck>" --pdf` 零额外依赖同步原子交付 `deck.pptx + deck.html + deck.pdf`；`build.py ingest "<deck>" --doc report.md|.docx|.pdf [--atmosphere swiss-grid]`（或 `scripts/ingest_doc.py`）可将长文档结构化拆解为配方计划与项目脚手架；`scene_recipes.py` 扩至 10 套配方（新增 `swiss-data-poster` / `swiss-split-grid` 与第 19 套 `swiss-grid` 策展色板）；已有企业模板需仅改文案保留原动画与母版样式时，使用 `scripts/fill_pptx_placeholders.py inspect` → `fill --edits edits.json --out filled.pptx` 原位无损直填。
- **E 键改字真回写、CSV/XLSX 纯标准库直出图表与 8 类高阶图/12 套配方（`v4.3`）**：`build.py first-draft "<deck>" --apply-edits text-edits.json`（或 `scripts/apply_text_edits.py`）可将 `deck.html` `E` 键导出的改字清单按 `slide_id` 原子回写至 `web/slides/sNN.html` 并联动 `--only-slides` 增量重编；`scripts/data_to_chart.py data.csv|report.xlsx` 100% 纯标准库解析表格并自动路由至 `charts` / `advanced_charts`（新增 `gantt` 里程碑甘特图与 `funnel` 转化漏斗图，共 8 类高阶图）；`scene_recipes.py` + `_recipes_extended.py` 扩至 **12 套配方**（新增 `dual-visual-compare` 双图对比与 `academic-paper-defense` 学术三线实验表+公式页）。
- **桌面 `F5` 真机放映帧率探针（`v4.4`）**：需实测 PowerPoint 桌面全屏放映真实 FPS、掉帧率与黑闪/白闪帧时，运行 `python scripts/playback_probe.py live "<deck>/dist/deck.pptx" --update-report "<deck>/dist/deck.first-draft.json" --json`（离线视频分析用 `analyze <video.mp4>`）；无桌面环境或未执行探针时诚实标明 `unmeasured`，严禁编造帧率。
- **确定性「诊断 → 自动微修」闭环（`v4.5`）**：首稿质检或 `--visual-audit` 检出 `num-unit-split`（数字单位断行）、`cjk-widow`（标题孤字 `<br>`）或 `pixel_fail`（压图实测对比度不足）时，运行 `build.py repair "<deck>" --rebuild [--visual-audit]`（或直接在 `build.py first-draft` 加 `--auto-repair` 执行至多 1 轮安全微修）即可按白名单幂等修复源分片并联动 `--only-slides` 局部重编，绝不篡改事实文案且严格守住 `>= 28px`（14pt）字号底线。
- **Apple/Linear 级高克制动效、触感 UI 表面与程序化视觉底图引擎（`v4.6`）**：离线 `deck_shell` 新增 6 组零外部依赖原语（`data-yf-fx="blur-reveal|metal-sheen|odometer|pixel-reveal"`、`.yf-border-beam` 1px 沿边单色流光、`.yf-spotlight` 指针柔光、`.yf-edge-aurora` 底缘 24% 限域极光、`.yf-texture-card` 双层同心微光卡片与 `<canvas data-yf-orb="monochrome">` 单色 3D 点阵球，导出/打印态自动锁定 100% 清晰终态）；新增纯标准库 `scripts/procedural_art.py`（`python -S` 兼容）一键生成 5 套大师级 SVG/2K PNG 视觉主图（`thinking-orb`/`liquid-metal`/`edge-aurora`/`precision-grid`/`clay-totem`，内置 Quiet-Zone 安全落字区），并扩展至 **20 套色板（新增 `matte-graphite`）与 13 套场景配方（新增 `linear-kinetic-hero`）**。
- **十全高阶图（桑基/雷达）、企业品牌规范审计与 WPS/60fps 真机探针（`v4.7`）**：新增 `scripts/_adv_charts_v47.py`（`sankey` 三次贝塞尔原生矢量流向图 + `radar` 多维雷达对比图，共 **10 类高阶原生图表**，并打通 `data_to_chart.py` 的 `.csv`/`.xlsx` 自动直出）；新增纯标准库 `scripts/brand_audit.py` 与 `build.py brand-audit <pptx|deck> --brand-spec spec.json` 自动校验授权字体、品牌色 CIELAB $\Delta E$、LOGO 禁区/安全边距与正文字号；`scripts/playback_probe.py live` 新增 `--host auto|powerpoint|wps` 与 `--capture auto|ddagrab|gdigrab`（支持 Windows Desktop Duplication 60/120fps 高刷采集及自动降级）。
- **多 Sheet Excel/CSV 一键整稿与品牌合规自动收敛闭环（`v4.8`）**：新增纯标准库 `scripts/data_deck.py` 与 `build.py data-deck <deck> --data <workbook.xlsx|csv_dir>`，自动枚举全部有效工作表/CSV、智能路由至原生或 10 类高阶图并确定性零幻觉提炼主 KPI 与洞察，一键生成可编译整套数据汇报工程；`auto_repair.py` 与 `build.py` 接入 `--brand-audit-json` / `--brand-spec --auto-repair`，幂等收敛未授权字体、越界非品牌色（最近 CIELAB $\Delta E$ 替代色）与正文小字号；`scene_recipes.py` `data-focus` 原生兼容 `advanced_charts`/`charts` 列表与 `points` 简写；`tests/run_all.py` 新增 `--pw-workers`（默认 3）隔离无头浏览器并发争抢。
- **零黑闪平滑 × 淡入淡出呼吸编舞、透明溶图与展陈三配方（`v4.10`）**：原生 OOXML 淡入淡出与 Morph 回退统一写入 `<p:fade thruBlk="0"/>`（0 黑闪纯交叉淡化，`refined: 480ms` / `cinematic: 640ms`），离线 `deck.html` 同步支持 `data-pptx-rot` 实时旋转插值；`_motion_rules.py:plan_morph_fade_rhythm` 与 `scene_recipes.scaffold_deck` 在明暗极性反转、连续平滑与收官页自动穿插纯淡入淡出呼吸停顿；新增 `scripts/ink_blend.py`（`paper-strip` / `dark-feather` / `edge-feather` / `soft-halo` / `celestial-ring`）根治图片贴纸硬边；`scene_recipes.py` + `_recipes_v410.py` 扩至 **19 套配方**（新增 `ink-vertical-cover`、`tri-screen-gallery`、`moon-gate-medallion`）。
- **字图穿插 3 层景深、原生 `morph-char` 飞字重组与宽银幕三配方（`v4.11`）**：双端打通 `transition: "morph-char"` / `"morph-word"`（PPTX 原生 `<p159:morph option="byChar"/>` + `deck_shell.js` 逐字符 FLIP 飞移重组）；`scripts/ink_blend.py` 新增第 6 模式 `subject-cutout` 提取前景主体剪影；`scene_recipes.py` + `_recipes_v411.py` 扩至 **22 套配方**（新增 `depth-sandwich-hero`、`kinetic-type-manifesto`、`cinematic-split-lens`），21 套策展色板通用。
- **原生 2K 镜窗推拉变焦与电影导演一键零手写编舞（`v4.12`）**：`<img>` 新增 `data-yf-lens="x,y,w,h"` 双端直出原生 OOXML `<a:srcRect>` 且共享 2K 原图 Blob 实现 60fps 镜头推进/摇镜（同步新增第 23 套配方 `macro-lens-zoom`）；新增顶层纯标准库 `scripts/director_engine.py` 与 `build.py direct <deck> --brief brief.json [--media-dir imgs] [--build] [--pdf] [--visual-audit]`，4 套导演预设零手写 HTML 一键自动串联素材溶边、前景抠图、2K 推镜与「动-静-动-静」波浪分镜。
