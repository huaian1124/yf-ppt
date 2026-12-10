# 可编辑原生首稿（v2.0.0 单页速查）

标准：**1920×1080 高清、120fps 流畅、原生可编辑字表图、无硬盒有机电影级动态转场**。读完本页直接开工。

## 1. 结构与命令

```text
<deck>/
├── yf-deck.json          # title, ratio:"16:9", canvas:[1920,1080], slides[{title,notes,sources,charts,motion_layers}]
├── web/theme.json        # font_style(tech|sans|serif|editorial|poster|kinetic|wenkai), motion(refined|cinematic), global_css
├── web/slides/s01.html.. # 顶行 <!-- slide: {"slide_number":1,"bg":"#0B1117","transition":"morph","transition_dur":820} -->
└── assets/media/*.jpg    # 同画风本地高清素材（禁外链/水印）
```

```powershell
python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/verify_first_draft.py" "<deck>/dist/deck.pptx" --compact
```

## 2. 审美、120fps 与零顿挫红线

- **视觉**：深炭棚 `#0B1117` × 冷白 `#F4F6F9` 交替 + 1 主强调色（禁 AI 紫蓝渐变）；主标 `46–76px`、正文 `20–24px`、`letter-spacing:0`（全大写短标签用无衬线防 LibreOffice 截字）；图上文字加羽化暗晕保 WCAG ≥ 4.5:1。
- **拒硬盒、零空壳**：**禁生硬 3D `prism`/方块翻页**；以有机几何 Morph 造多样性。内容页 Morph `680–900ms`，主标题/核心卡 `delay<=80ms` 随切页到位，杜绝“先露空框再补字”。
- **120fps**：原生稿 ≤ 12 MB、零散小图 ≤ 8/页（矢量原语零位图增量，拨轮自动媒体去重）；视频路线用 `scripts/cinematic/video.py --preset 1080p120 --scrim-left 0.56` 将暗角预烘焙进 **1080p 120fps** MP4。

## 3. 有机转场与 `motion_layers` 原语

**HTML 属性**：`transition` 主干用 `morph`（独立叶子 `data-morph-id="xxx"` 禁叠入场），终章用 `fade`；支持 `data-pptx-rot` / `data-pptx-shadow="deep-slot|lens-soft|text-subtle|fan-fold"` / `data-pptx-fill="slide-bg"`；微动效 `data-anim`：`fade` · `cinema-fade` · `float-up` · `float-left` · `scale-in` · `barn-h`（中央劈裂展开）· `wipe` · `blinds-h`。

**`yf-deck.json` `motion_layers`（1 行调用，自动垫于文字下 `z:"behind"`）**：
- **花瓣旋转镂空**（1.65× 对角线零露边）：`{"type":"petal_bloom","mode":"morph|single_slide","state":"closed|open","hole_ratio":0.15}`
- **原生 `pie` 同轴折扇**（`useBgFill` 旋转画面不歪 + 折痕影）：`{"type":"folding_fan","corner":"bottom_right|bottom_left|bottom_center","state":"folded|open","blades":7,"radius":1020}`
- **电影双幕推镜 + 羽化缎带**：`{"type":"cinema_curtain","mode":"single_slide|morph","state":"closed|open","zoom_image":"assets/media/hero.jpg"}` + `{"type":"ribbon_bar","bounds":[360,540,1200,56],"alpha":0.18}`
- **透视胶囊浪 / 轮盘变焦**（无硬切跨章）：`{"type":"capsule_wave","rects":[[120,620,380,140],[560,580,380,180]]}` · `{"type":"wheel_anchor","state":"center|left|right","rot":35}`
- **谐波光圈 / 双态拨轮 / 光学透镜 / 导游环 / 羽化暗晕**：
  - `{"type":"bg_dim","alpha":0.42}` + `{"type":"aperture_rings","mode":"locked|expanded|directory","outer_d":880}`
  - `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":["assets/media/a.jpg","..."]}`
  - `{"type":"optical_lens","image":"...","x":1278,"y":216,"w":524,"h":524,"shape":"circle|arc_right|arc_left"}`
  - `{"type":"orbit_ring","cx":1540,"cy":478,"d":566,"rot":45,"color":"EA580C","z":"behind"}`
  - `{"type":"gradient_scrim","direction":"left|right","span":0.60,"color":"070D14","alpha":0.74}`

## 4. 图表、表格与验收

- **原生图表**：白底壳与图题放 HTML 外层，绘图区写 `data-yf-native-chart="<id>"`；`yf-deck.json` 填 `charts`（`column|bar|line`, `box`, `categories`, `series`, `number_format`, `line_width_pt`, `marker_size`, `point_colors`）。`<table>`/`<ul>` 自动保留粗体、徽标色与圆点 `•`。
- **验收**：输出 `dist/deck.pptx` / `dist/deck.html` / `review.html`；跑 `verify_first_draft.py --compact`（0 错误、无硬盒预警、`fps120_ready:true`）+ `verify_deck.py --skip-pptx` + LibreOffice 渲染逐页看图。
