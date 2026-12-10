# 净板重绘、HTML 还原与原生 PPTX 工程协议（精简速查版）

返回 [主入口](../workflow.md)。涵盖四路素材路由、像素量测、分片组装、HTML/PPTX 编译与无浏览器回退完整能力。

## 1. 四路素材路由与裁切纪律
动手前先运行 `<python> scripts/measure_slide_layout.py --ref-dir assets/reference --out verify/layout-skeleton.json --json` 获取精确 `1920×1080` 骨架与 `backdrop_recommendation`：

| 路径 | 适用素材 | 标准工具与实现 | 严禁 |
| --- | --- | --- | --- |
| **路径 1：满版净板** | 光影/流光/肌理/连贯实景底图或 `clean_backdrop_plate` | 以 `sN.png` 作 `--ref` 重绘无字净板 `assets/plates/sN-bg.png` 写入 `bg_image`（`html_to_pptx` 写锁定 `<p:bg>` 按 SHA-1 去重） | 禁拿纯黑或 10% CSS 渐变糊弄复杂光影；禁 `<feTurbulence>` 等重 SVG 滤镜 |
| **路径 2：透底物件** | 角色、插画、立体器物、图标 | `asset_sheet.py prompt/slice` 生成真透明网格 PNG/WebP（最多 6 件/张） | 禁从参考图硬裁带底光晕的插画 |
| **路径 3：精准裁切** | 照片、截图、地图 | `crop_asset.py --bbox x,y,w,h --coord-space 1920x1080 --mask pill|circle|rounded:R --fade-edge bottom:30 --matte-bg "#HEX"` | 禁把带清晰中文正文的斜贴纸整块裁图；禁悬空硬切边 |
| **路径 4：原生对象** | `flat_solid` / 轻渐变 / 文字 / 表格 / 简矢量 | 原生 HTML/CSS/SVG + `yf-deck.json` 原生 `charts` | 禁把带字整页塞进 `<img>` |

## 2. 分片组装（`deck_shell.py`）与跨端规则
- 写共享 `web/theme.json`（跨页类放 `global_css`；`font_style` 可选 `sans|tech|serif|editorial|poster|kinetic|wenkai`；`motion` 可选 `none|refined|cinematic`）与单页分片 `web/slides/s01.html..sNN.html`（单页 `<style>` 自动按 `.slide[data-slide="N"]` 隔离）。
- 组装命令：`<python> scripts/deck_shell.py --slides-dir web/slides --theme web/theme.json --ratio 16:9 --out web/index.html --json`。
- **跨端字阶（`2px = 1pt`, `6350 EMU/px`）**：现场演讲主标 `84–140px`、正文 `26–36px`；数据传阅主标 `42–58px`、正文/表格 `17–24px`；粗体大标与 KPI 设 `letter-spacing: 0` 防字距粘连；`bg_image: ""` 可在单页显式关闭默认底图。
- **同源动效协议**：支持 `data-transition="morph|prism|push|push-up|wipe|zoom|fade"`、`data-transition-dur`、`data-morph-id`、`data-pptx-rot`（原生旋转零截图）、`data-pptx-shadow="deep-slot|lens-soft|text-subtle"`、`data-pptx-fill="slide-bg"`（`useBgFill="1"`），以及 `data-anim="fade|cinema-fade|float-up|float-left|scale-in|wipe|wipe-up|wipe-right|blinds-h|blinds-v"`、`data-anim-order/delay/dur/offset/trigger`。

## 3. 快速核验、原生 PPTX 编译与无浏览器回退
1. **快速 HTML 核验（约 3 秒）**：
   `<python> scripts/verify_deck.py --html web/index.html --ref-dir assets/reference --out-dir verify --skip-pptx --summary --crops`（改单页加 `--slides N`）。
2. **编译原生 `.pptx` 与终审**：
   `<python> scripts/html_to_pptx.py --html web/index.html --out dist/deck.pptx --audit`
   `<python> scripts/verify_deck.py --html web/index.html --pptx dist/deck.pptx --ref-dir assets/reference --out-dir verify --summary --crops`
   （常规首稿推荐直接调用上层 `<skill>/scripts/build.py first-draft <deck>` 一步组装、注入图表/备注/`motion_layers` 并跑 `verify_first_draft.py`）。
3. **无 Chromium 回退**：构建 `manifest_version: 1` 后跑 `<python> scripts/html_to_pptx.py --from-manifest manifest.json --assets-dir . --out dist/deck.pptx --audit --json`，再由 `soffice --headless --convert-to pdf` + `pdftoppm`/PyMuPDF 渲染核查。

## 4. 高频踩坑速查
| 现象 | 标准修复 |
| --- | --- |
| `<1920px` 视口裁切 | 统一用 `deck_shell.py` 内置 `fitStage()` |
| 软阴影边缘发灰/锯齿 | 纯色底改 `--remove-bg none --fade-edge ... --matte-bg "#HEX"` |
| 粗体英文/数字粘连或折行 | 设 `letter-spacing: 0` 并预留行宽余量 |
| PPTX 表格丢失状态徽标/粗体 | 编译器已自动提取单元格单徽标底色与主导 `<strong>`，复杂样式亦可直接设在 `<td>` |
| PPTX 图表外框/标题被隐藏 | 外框与标题放外层，仅纯绘图区域写 `data-yf-native-chart` |
| 卡片内填充块与父边框出现白缝 | 内部填充块按边框宽内缩，或由外容器统一绘框 |
