# 可编辑原生首稿（自包含速查手册）

常规新建或整稿翻新统一走本流程：**16:9（1920×1080）高清画布、120fps 流畅渲染、原生可编辑文字/表格/图表、多样化原生动态转场**。读完本页即可直接开工，无需跳读其他文档。

## 1. 项目骨架与最小运行流

```text
<deck>/
├── yf-deck.json          # 清单：title, ratio, canvas:[1920,1080], slides[{title, notes, sources, charts, motion_layers}]
├── web/theme.json        # 主题：font_style(tech|sans|serif|editorial|poster|kinetic|wenkai), motion(refined|cinematic), global_css
├── web/slides/s01.html.. # 单页分片，顶行注释：<!-- slide: {"slide_number":1,"bg":"#0B1117","transition":"morph","transition_dur":960} -->
└── assets/media/*.jpg    # 高清同画风本地素材（禁外链/禁水印）
```

初始化与构建验收命令（默认输出紧凑摘要，省上下文 Token）：

```powershell
python -X utf8 "<skill>/scripts/setup_runtime.py" "<deck>" --mode build
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/build.py" first-draft "<deck>"
& "<deck>/.yf-ppt-runtime/Scripts/python.exe" -X utf8 "<skill>/scripts/verify_first_draft.py" "<deck>/dist/deck.pptx" --compact
```

## 2. 画风、排版与 120fps 高清红线

- **配色反套路**：禁默认 AI 紫蓝渐变与泛黄米底；科技/汇报用深炭棚 `#0B1117` × 通透冷白 `#F4F6F9` 明暗交替 + 1 个高饱和强调色（如信号橙 `#EA580C` / 朱砂红 `#C8102E`）。同套配图须由同一母图派生不同镜头（全景/特写/俯视/收尾）。
- **可读性铁律**：`1920×1080` 下主标 `46–76px`、小标 `24–30px`、正文 `20–24px`、`letter-spacing:0` 防粗体粘连；叠加图片文字须加羽化暗晕确保 WCAG 正文 ≥ 4.5:1、标题 ≥ 7:1；单页不超过 450 字。
- **120fps 性能红线**：① 原生无视频稿控制 PPTX 体积 ≤ 12 MB、单页零散小图 ≤ 8 张、大阴影 ≤ 3 层；② 需内嵌视频时用 `scripts/cinematic/video.py --preset 1080p120 --scrim-left 0.56` 直接将左羽化暗角预烘焙进 **1080p 120fps** MP4 与首帧 PNG（零前景半透明矢量重绘掉帧）。

## 3. 多样化原生转场与 `motion_layers` 原语速查

### A. 网页分片声明（HTML + PPTX 同源）
- **跨页转场**（`slide` 顶行 `transition`）：`morph`（主干，配同名独立叶子 `data-morph-id="xxx"`）· `prism`（跨章 3D 立体棱柱）· `push-up` · `wipe` · `zoom` · `fade`（终章短切）。
- **原生旋转与阴影直通**：在元素上加 `data-pptx-rot="-90"`（原生 `shape.rotation` 零截图）、`data-pptx-shadow="deep-slot|lens-soft|text-subtle"`、`data-pptx-fill="slide-bg"`（`<p:sp useBgFill="1">`）。
- **页内二段微动效**（`data-anim` + `data-anim-delay` + `data-anim-dur` + `data-anim-offset`）：
  `float-up` · `float-left` · `scale-in` · `wipe` / `wipe-up` / `wipe-right` · **`blinds-h`**（目录双拍水平百叶窗）· **`cinema-fade`**（电影封底 `delay=900ms, dur=850ms` 呼吸显影）。**严禁对已配对 `data-morph-id` 锚点叠加入场动画。**

### B. `yf-deck.json` 高级原生动效原语（每页 `motion_layers` 1 行调用）
编译期自动注入精确 Z-order（`z:"behind"` 垫于文字下，`z:"front"` 置顶）并自动按哈希共享媒体流保 120fps 轻量：
- **四层差速逆旋谐波光圈**（开场闭锁 P00 → 旋开封面 P01 → 叠瓦横排四环目录 → 收束）：
  `{"type":"bg_dim","alpha":0.34}` + `{"type":"aperture_rings","mode":"locked|expanded|directory|closing","cx":960,"cy":540,"outer_d":900,"use_bg_fill":true}`（外径 ≤ 94%H 防超画幅穿帮）
- **边缘双态章节拨轮**（章节页 22% 展翼 `+90°` 拨转 ↔ 正文页 6% 极窄弧轨让出 88% 画布）：
  `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":["assets/media/a.jpg","..."]}`
- **零位图细线导游环**（套住图表峰值/核心结论，跨页旋转导视）：
  `{"type":"orbit_ring","cx":1200,"cy":420,"d":180,"rot":45,"color":"EA580C"}`
- **光学折射弧镜 / 放射光盘 / 3-stop 电影羽化暗晕**：
  `{"type":"optical_lens","image":"...","x":1300,"y":180,"w":520,"h":720,"shape":"circle|arc_right|arc_left"}`
  `{"type":"sunburst","cx":960,"cy":540,"d":1100,"rot":30,"alpha":0.22}`
  `{"type":"gradient_scrim","direction":"left","span":0.58,"color":"070D14","alpha":0.62}`（封底去 UI 噪音：撤顶栏/进度条/Q&A 灰框，全幅出血 + 衬线主标 + 0.9s 呼吸显影）

## 4. 原生可编辑图表、表格与交付

- **图表**：HTML 中把白底外框与图标题放在外层，仅纯绘图占位区写 `data-yf-native-chart="<id>"`；在 `yf-deck.json` 对应页填 `charts`（`type: column|bar|line`, `box:[x,y,w,h]`, `categories`, `series`, `number_format:"0.0\"%\""`, `line_width_pt:3.2`, `marker_size:9`, `point_colors`）。
- **表格与列表**：直接写标准 `<table>`/`<ul><li>`，编译器自动保留单元格边框、主导粗体、徽标底色与无序列表圆点 `•`。
- **交付核验**：`dist/deck.pptx`、`dist/deck.html`、`review.html` 落盘后，用 `verify_deck.py --skip-pptx` + LibreOffice/PowerPoint 渲染逐页检查文字折行、对比度与图表边界，并如实注明实机放映核验边界。
