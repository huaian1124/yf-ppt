# 可编辑原生首稿（v2.12.0 单页速查）

标准：**`1920×1080` 逻辑画布 × 2K 级清晰度（矢量无限分辨率 + 2×DPR 切片 + 1.5× 圆镜 + 2K 底图）、120fps 流畅、8 种可编辑原生图表、无硬盒有机动效、去 AI 味策展审美**。读本页直接开工；追求画册级构图与极性节奏可按需查阅 [旗舰审美手册](aesthetic-mastery.md)。

## 1. 目录结构、最小 `s01.html` 骨架与命令

重导时保留 `dist/*.yf.json` 导出记录；手工改稿另存为新文件，冲突时传 `--out-name "复核稿.pptx"`。

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], slides[{title,notes,sources,charts,motion_layers}]
├── web/theme.json        # palette(7 套预设), font_style, accent, polarity, bg, motion:"refined"|"cinematic"
├── web/slides/s01.html.. # 顶行 <!-- slide: {...} --> + 纯内页节点（严禁在外层再嵌套 class="slide"！）
└── assets/media/*.jpg    # 同画风本地高清素材（全幅背景优先 2560×1440，硬底线 >=1920×1080，禁外链/水印）
```

**最小可运行 `web/slides/s01.html` 骨架**（引擎自动包裹外层 `.slide`，分片内**切勿**嵌套 `class="slide"` 否则第 2 页起会丢失内容）：

```html
<!-- slide: {"slide_number":1,"bg":"#151311","transition":"morph","transition_dur":820} -->
<div class="cover-stage" style="padding:110px 120px;display:flex;flex-direction:column;justify-content:center;height:100%;">
  <p style="font-size:28px;color:var(--accent-text);letter-spacing:0.12em;">2026 ANNUAL REVIEW</p>
  <h1 style="font-size:104px;line-height:1.08;color:var(--text-primary);margin:20px 0 28px;">用工程化重塑交付效率</h1>
  <p style="font-size:30px;color:var(--text-secondary);max-width:960px;">3 条核心产线实测周期压缩 64%，零回归上线</p>
</div>
```

```powershell
# 已装系统 Chrome/Edge 可加 --skip-browser 跳过约 200MB Chromium 下载
python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build
# 可选：从参考图自动抽取零 Tailwind 视觉 DNA 并生成 web/theme.json
python -X utf8 "<skill>/scripts/extract_palette.py" ref.png --out "<deck>/web/theme.json" --compact
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/verify_first_draft.py" "<deck>/dist/deck.pptx" --compact --strict-aesthetic
```

## 2. 反 AI 味、真实字号、120fps 与零顿挫铁律

- **真实投影字号（`1920×1080` 下 `1px = 0.5pt`！）**：**正文硬下限 `>=28px（14pt）`**、小标 `34–40px（17–20pt）`、内容主标 `56–76px（28–38pt）`、封面主标 `96–120px（48–60pt）`、页脚 `>=22px（11pt）`。推 `editorial-tech`（思源宋体大标 × 思源黑体正文 × `Bahnschrift` 等宽数字），PPTX ≥28px 自动开 `kern="1200"`；左对齐防孤字，严禁空壳大卡。
- **按题材溯源配色 + 显式底色保真 + 双向 WCAG ≥4.5:1**：禁用 Tailwind/紫蓝原值，也**禁无脑全篇套暖米白默认皮**（科技/产品/发布会优先 `apple-keynote` 冷静银白 `#F5F5F7` + 纯白统一面板；学术/制造/人文可选暖宣纸/青瓷/钴蓝，或用 `extract_palette.py` 抽参考图 DNA）。引擎保真保留显式 `bg` 为 `--surface-1`（低彩度灰底不偏色），双向搜索校准 `--accent-fill`/`--accent-text`/`status_*`，暗底原生图表文字、网格线与折线标签衬底自动跟随极性；**深浅极性按章节切换**。
- **统一面板、同心圆角、盘古空格与反套路**：同级要点优先用 **`.unified-panel` + `.hairline-row`** 替代碎片多卡（三卡上限 1 页）；嵌套圆角遵循 `R_inner = max(0, R_outer - padding)`；**中英文单词间加半角空格**；非顺序内容勿滥标 `01/02/03`；禁 Emoji 刷屏、文字墙、AI 假名、装饰大数字与工具/占位痕迹（合法 `Product Demo` / `Live Demo` 已放行）；Liquid Glass 仅限悬浮功能层/封面徽章，亮底配 `.glass-clear-dim`。
- **尾页由 AI 自主判断三选一（优先直接调用 `smart_finale`，`mode:"auto"` 按全稿标题/载荷自动分派，亦可显式选 `decision|defense|essay`；同时给 `actions` 与 `anchors` 时向 `stderr` 提示未展示字段；全尾页同步写入 `<a:latin>`+`<a:ea>` 中文字体）**：
  - **`decision`（业务汇报 / 立项评审 / 季度复盘）**：纯色净底 + 左拍板结论（顶部主色强调短线）+ 右 Apple HIG 发丝面板承载 **1–4 行真实行动**（`stagger:true` 逐行 `140 + row*130ms` 真交错，随境柔影；超 4 行报错、空清单阻断）；
  - **`defense`（答辩 / 竞赛 / 竞聘 / 职业规划）**：强相关行业真实意象 + 上半部核心主张 + 底部通栏 **1–3 项硬核指标记忆锚条**（`value`/`label` 均必填，保留数字 `0`，超 3 项报错）；
  - **`essay`（公开演讲 / 发布会 / 品牌分享）**：`visual_essay_finale` + `parallax_pair`（或微动视频）做动态负空间口袋 + 双行轻重金句 + 四角画册框 + 四拍停顿电影随笔尾页。
- **拒硬盒、零空壳、2K 清晰且 120fps**：常规首稿禁 3D `prism`/方块翻页；内容页 Morph `680–900ms` 且主标题/核心卡 `delay<=80ms` 直出；原生稿 `<=12 MB`、`optical_lens` 默认 `1.5×` 2K 密度；视频主力 `video.py --preset 1080p120 --scrim-left 0.56`（可选 `1440p60` 与 `--audit-text-box` 抽首/中/末 3 帧查 WCAG）。

## 3. 题材驱动 5 大原生动效家族 & `motion_layers` 原语

> **反单调铁律**：**严禁每份 PPT 都默认加折扇/花瓣**！按题材只选 **1 套主家族**（可辅以 1 项微锚点），相邻大视觉页交替 X/Y 运动轴，百叶 `blinds` 仅限首幕/终章（全稿 `<=2` 次）。

| 动效家族 | 优先适用题材 | 推荐原生原语组合（零折扇套娃） |
| --- | --- | --- |
| **A. 剧场叙事 × Hub 下钻** | 商业汇报、产品三大卖点、城市/品牌发布、案例拆解 | `bookend_blinds`（首尾）+ `stage_anchor` + `accordion_deck`（末项 `side:"left"` 镜像）+ `depth_rail` + `parallax_frame` |
| **B. 极简工程 / 精密仪表** | 工科答辩、硬件/芯片、科研实验、数据架构 | `depth_rail(linear)` + `parallax_frame` + 局部 `orbit_ring` / `capsule_wave`（**不加折扇/花瓣**） |
| **C. 电影双幕 / 高燃路演** | 年度总结、发布会开场、战略宣言 | `cinema_curtain` + `ribbon_bar` + `parallax_frame(framed→full)` |
| **D. 东方折韵 / 策展画册** | 文旅、文化、教育演讲、设计作品集、职业规划 | `petal_bloom` + `folding_fan`（全稿出现 `<5` 页）+ `optical_lens` |
| **E. 谐波光圈 / 小组汇报** | 多章并行汇报、校园小组展示 | `aperture_rings` + `edge_rotor`（双态礼让） |

**HTML 属性**：主干 `morph`（`data-morph-id` 禁叠入场），首尾可选 `blinds` / `blinds-horz` / `fade`；直通 `data-pptx-rot` / `data-pptx-shadow="deep-slot|lens-soft|text-subtle|fan-fold"` / `data-pptx-fill="slide-bg"`；`data-anim`：`fade` · `cinema-fade` · `float-up` · `float-left` · `scale-in` · `barn-h` · `wipe` · `blinds-h`。

**`yf-deck.json` `motion_layers`（1 行调用，自动继承 OKLCH 主题色与随境柔影，默认 `z:"behind"`）**：
- **首尾 3D 百叶幕启/幕落**：`{"type":"bookend_blinds","dir":"vert|horz","dur_ms":1100}`（自动补齐 `mc:Ignorable="p14"`，限 P2 揭幕与终章落幕）
- **侧边极简虚线深度电梯轨**：`{"type":"depth_rail","side":"left|right","mode":"depth|linear","level":"hub|detail","progress":0.0}`
- **三幕主视觉舞台锚点**：`{"type":"stage_anchor","image":"assets/media/hero.png","state":"hidden|stage|corner|fullbleed","corner":"bottom_right"}`
- **底外预埋叠卡手风琴（末项支持 `side:"left"` 镜像）**：`{"type":"accordion_deck","state":"stowed|open","side":"right|left","count":3,"cards":[{"title":"...","body":"..."}]}`
- **正交轴全出血视差 & 框景扩满**：`{"type":"parallax_frame","image":"assets/media/scene.jpg","state":"off_right|off_top|framed|full","scrim_alpha":0.28}`
- **智能尾页路由器（`mode:"auto"|"decision"|"defense"|"essay"`）**：
  - 通用自动路由：`{"type":"smart_finale","mode":"auto","headline":"批准 Q3 研发预算并本周冻结接口","summary":"...","stagger":true,"actions":[{"action":"完成算力扩容审批","owner":"研发总监","due":"本周五","tag":"待拍板"}]}`
  - 答辩记忆锚快捷原语：`{"type":"defense_finale","line1":"立足现场工程","line2":"让每一步校准都有据可依","anchors":[{"value":"99.4%","label":"产线实测良率"},{"value":"-38%","label":"节拍耗时降幅"},{"value":"3 项","label":"已落地专利与样机"}],"identity":"申请人 · 学院/岗位","page_tag":"14 / 14"}`
  - 电影随笔高光尾页 + 零视频双层视差：`{"type":"parallax_pair","bg_image":"assets/media/sky.jpg","subject_image":"assets/media/plane.png","bg_offset":[-80,35],"fg_offset":[22,-16],"scrim_alpha":0.34}` · `{"type":"visual_essay_finale","pocket":"top_left|mid_left|low_left","line1":"向上的高度","line2":"源于向下的积累","tl":"OCEAN · ESSAY","tr":"12 / 12","bl":"底部收束句","br":"—— 2027","stagger":true}`
- **东方折韵（仅家族 D 按需选用）**：`{"type":"petal_bloom","mode":"morph|single_slide","state":"closed|open","hole_ratio":0.22}` · `{"type":"folding_fan","corner":"bottom_right","state":"folded|open","blades":7,"radius":980}`
- **双幕推镜 / 胶囊浪 / 轮盘变焦 / 光圈拨轮**：
  - `{"type":"cinema_curtain","mode":"single_slide|morph","state":"closed|open","zoom_image":"assets/media/hero.jpg"}` + `{"type":"ribbon_bar","bounds":[360,540,1200,56],"alpha":0.18}`
  - `{"type":"capsule_wave","rects":[[120,620,380,140],[560,580,380,180]]}` · `{"type":"wheel_anchor","state":"center|left|right","rot":35}`
  - `{"type":"bg_dim","alpha":0.42}` · `{"type":"aperture_rings","mode":"locked|expanded|directory","outer_d":880}` · `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":[...]}` · `{"type":"optical_lens","image":"...","x":1278,"y":216,"w":524,"h":524,"shape":"circle"}` · `{"type":"orbit_ring","cx":1540,"cy":478,"d":566,"rot":45,"stroke_pt":0,"z":"behind"}` · `{"type":"gradient_scrim","direction":"left|right","span":0.60,"color":"151311","alpha":0.74}`

## 4. 8 种原生图表、表格与闭环验收

- **8 种原生可编辑图表**：外框与图题放 HTML，绘图区写 `data-yf-native-chart="<id>"`；`yf-deck.json` 填 `charts`（`type`: `column|stacked_column|bar|stacked_bar|line|area|doughnut|pie`，支持 `box`/`categories`/`series`/`number_format`/`line_width_pt`/`marker_size`/`point_colors`/`legend`；字体、主色、网格线与折线标签衬底自动跟随深浅极性）。`<table>`/`<ul>` 自动保留粗体、徽标色与圆点 `•`。
- **闭环验收与终审三测**：
  1. `build.py first-draft` 与 `verify_first_draft.py --compact --strict-aesthetic` 统一阻断 7 项必过红线（覆盖顶层/组合/原生表格/继承字号 `>=14pt`、全屏位图裁切与放大真实有效宽、尾页强校验）；
  2. 跑 `verify_deck.py --skip-pptx` + `aesthetic_audit.py <render_dir> --compact`（按真实 `P95 - P05` 校验灰度动态范围）；
  3. 10 秒终审三测（详见 [aesthetic-mastery.md](aesthetic-mastery.md)）：**① 缩略图看章节极性呼吸与重心变化；② 去色看明度主次；③ 每页能否删掉 1 个冗余装饰而不损信息？**
