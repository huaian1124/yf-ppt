# 可编辑原生首稿（v2.4.0 单页速查）

标准：**`1920×1080` 逻辑画布 × 2K 级清晰度（矢量无限分辨率 + 2×DPR 切片 + 1.5× 圆镜 + 2K 底图）、120fps 流畅、可编辑字表图、无硬盒有机动效、去 AI 味策展审美**。读本页直接开工。

## 1. 结构与命令

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], slides[{title,notes,sources,charts,motion_layers}]
├── web/theme.json        # palette(warm-editorial|ink-studio|celadon-craft|cobalt-press|burgundy-folio|obsidian-brass), font_style(editorial-tech|tech|serif|...), accent, motion
├── web/slides/s01.html.. # 顶行 <!-- slide: {"slide_number":1,"bg":"#151311","transition":"morph","transition_dur":820} -->
└── assets/media/*.jpg    # 同画风本地高清素材（全幅背景优先 2560×1440，硬底线 >=1920×1080，禁外链/水印）
```

```powershell
python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build
# 可选：从用户标杆参考图自动抽取零 Tailwind 视觉 DNA 并生成 web/theme.json
python -X utf8 "<skill>/scripts/extract_palette.py" ref.png --out "<deck>/web/theme.json" --compact
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/verify_first_draft.py" "<deck>/dist/deck.pptx" --compact --strict-aesthetic
```

## 2. 反 AI 味、真实字号、120fps 与零顿挫铁律

- **真实投影字号（`1920×1080` 下 `1px = 0.5pt`！）**：**正文硬下限 `>=28px（14pt）`**、小标 `34–40px（17–20pt）`、内容主标 `56–76px（28–38pt）`、封面主标 `96–120px（48–60pt）`、页脚 `>=22px（11pt）`。推 `editorial-tech`（思源宋体大标 × 思源黑体正文 × `Bahnschrift` 等宽数字），PPTX ≥28px 自动开 `kern="1200"`；左对齐防孤字，严禁空壳大卡。
- **去 Tailwind 策展配色**：**禁用 Tailwind `slate/gray/orange/indigo` 原值（如 `#0F172A`/`#1E293B`/`#EA580C`）**；选用 `theme.palette` 或自定品牌 `accent`，引擎自动按 OKLCH 生成 `--accent-50..900`、品牌微染 `--neutral-50..950`、`--surface-1/2/3` 与随境 `--shadow-tint`；**深浅极性按章节切换，禁止逐页机械交替**。
- **反套路、同心圆角与真内容**：同一版式全稿 `<=2` 次、**三卡并排上限 1 页**；嵌套圆角遵循同心公式 `R_inner = max(0, R_outer - padding)`（内置 `.r-concentric-wrap`/`.r-concentric-inner`）；禁 **Emoji 刷屏、文字墙（单框>180字/单页>450字）、AI 紫蓝渐变与假人名（Sarah Chen / Acme Corp 等）**；默认关闭装饰大数字与背景水印；每页至少含 1 个具体数字/案例/图/实景素材；备注 `>=15` 字；**禁现工具名、版本号或 `DEMO` 字样**。
- **拒硬盒、零空壳、2K 清晰且 120fps**：禁 3D `prism`/方块翻页；内容页 Morph `680–900ms` 且主标题/核心卡 `delay<=80ms` 直出；原生稿 `<=12 MB`、零散小图 `<=8/页`；`optical_lens` 默认 `1.5×` 2K 像素密度；视频高刷主力 `video.py --preset 1080p120 --scrim-left 0.56`，2K 视频可选 `--preset 1440p60`（严格符合 H.264 Level 5.1）。

## 3. 有机转场与 `motion_layers` 原语

**HTML 属性**：主干 `morph`（`data-morph-id` 禁叠入场），终章 `fade`；直通 `data-pptx-rot` / `data-pptx-shadow="deep-slot|lens-soft|text-subtle|fan-fold"` / `data-pptx-fill="slide-bg"`；`data-anim`：`fade` · `cinema-fade` · `float-up` · `float-left` · `scale-in` · `barn-h` · `wipe` · `blinds-h`。

**`yf-deck.json` `motion_layers`（1 行调用，自动继承 OKLCH 主题色与随境柔影，默认 `z:"behind"`）**：
- **花瓣旋转镂空**：`{"type":"petal_bloom","mode":"morph|single_slide","state":"closed|open","hole_ratio":0.22}`
- **原生 `pie` 同轴折扇**：`{"type":"folding_fan","corner":"bottom_right|bottom_left|bottom_center","state":"folded|open","blades":7,"radius":980}`
- **电影双幕推镜 + 羽化缎带**：`{"type":"cinema_curtain","mode":"single_slide|morph","state":"closed|open","zoom_image":"assets/media/hero.jpg"}` + `{"type":"ribbon_bar","bounds":[360,540,1200,56],"alpha":0.18}`
- **透视胶囊浪 / 轮盘变焦**：`{"type":"capsule_wave","rects":[[120,620,380,140],[560,580,380,180]]}` · `{"type":"wheel_anchor","state":"center|left|right","rot":35}`
- **谐波光圈 / 双态拨轮 / 光学透镜 / 导游环 / 羽化暗晕**：
  - `{"type":"bg_dim","alpha":0.42}` + `{"type":"aperture_rings","mode":"locked|expanded|directory","outer_d":880}`
  - `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":["assets/media/a.jpg","..."]}`
  - `{"type":"optical_lens","image":"...","x":1278,"y":216,"w":524,"h":524,"shape":"circle|arc_right|arc_left"}`
  - `{"type":"orbit_ring","cx":1540,"cy":478,"d":566,"rot":45,"z":"behind"}`
  - `{"type":"gradient_scrim","direction":"left|right","span":0.60,"color":"151311","alpha":0.74}`

## 4. 图表、表格与闭环验收

- **原生图表**：外框与图题放 HTML，绘图区写 `data-yf-native-chart="<id>"`；`yf-deck.json` 填 `charts`（`column|bar|line`, `box`, `categories`, `series`, `number_format`, `line_width_pt`, `marker_size`, `point_colors`；字体/主色/网格线默认自动继承 OKLCH 主题令牌）。`<table>`/`<ul>` 自动保留粗体、徽标色与圆点 `•`。
- **验收**：产 `dist/deck.pptx`/`deck.html`/`review.html`；跑 `verify_first_draft.py --compact --strict-aesthetic` + `verify_deck.py --skip-pptx` + LibreOffice 渲染后跑 `aesthetic_audit.py <render_dir> --compact` 查全彩图与**灰度动态范围分层**。
