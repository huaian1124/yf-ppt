# 空间运镜与中式高审美排版（v3.1.0）

全稿坚持纯净原生 `p159:morph`，**严禁**使用 PowerPoint 预设花哨转场（禁 `page-curl`/`peel`/`curtains`/`doors`/`gallery`/`flip`/`switch`）。高级感来自克制的氛围底色、明确的字号阶梯、去套娃的无框构图，以及同一主体在相邻页之间的空间连续运动。

## 一、4 套中国高审美氛围色板

在 `web/theme.json` 中设置 `"palette"` 即可启用（全套零 Tailwind 默认色，且满足 WCAG AA/AAA 对比度）：

| 预设名 | 极性 | 底色 `bg` | 主墨 `ink` | 强调 `accent` | 适用气质 |
|---|---|---|---|---|---|
| `obsidian-silver` | `dark` | `#0E1013` | `#F2F3F5` | `#C8CDD6` | 黑银发布会、硬核科技与高管演说 |
| `xuan-paper` | `light` | `#F5F0E6` | `#1E1B18` | `#A82B24` | 暖米宣纸新中式、人文社科与品牌叙事 |
| `apple-mist` | `light` | `#F6F7F9` | `#1A1B1E` | `#2C5E9E` | 极简银白微光、产品评审与学术答辩 |
| `cinema-dusk` | `dark` | `#12151C` | `#ECEAE4` | `#C49A6C` | 暗夜电影单向渐晕、年度总结与案例展映 |

## 二、5 种纯 Morph 空间运镜

以下 5 种运镜全部由 `deck_shell.py` 内置原子类与原生 `data-morph-id` 驱动，网页 3 层 FLIP 引擎（含旋转角差插值）与 PowerPoint 原生 `p159:morph` 双向一致：

1. **电影推镜头（`scene-push`）**：给全幅实景图添加 `data-morph-id="scene-bg"`。导出引擎自动保留为可 Morph 的原生图片形状（不再折叠进 `<p:bg>`），相邻页放大 10%–15% 即可产生平滑推镜；搭配单向渐晕 `.scrim-left` / `.scrim-right` / `.scrim-bottom`（单层 `linear-gradient` 直出原生 `<a:gradFill>`）保护落字区可读性。
2. **进度锚轨（`morph-rail`）**：底栏放置 `.morph-rail-track` 与带 `data-morph-id="rail-thumb"` 的 `.morph-rail-thumb`，按章节推进横向平滑位移，形成不抢戏的叙事坐标。
3. **画廊景深滑移（`morph-gallery`）**：使用 `.morph-gallery-card` 并为相邻页主副画框赋相同 `data-morph-id`，主卡放大居焦、副卡退缩降透明度，自然完成多案例切换。
4. **弧形表盘旋进（`morph-arc-dial`）**：使用 `.morph-arc-dial` 并改变 `transform: rotate(...)` 角度，网页 FLIP 引擎自动通过 `Math.atan2` 计算最短弧度旋转差，PPTX 原生按 `rot` 插值旋转。
5. **宽银幕开合遮幅（`cinema-bars`）**：在封面或章节转折页放置 `.cinema-bar-top`（`data-morph-id="bar-top"`）与 `.cinema-bar-bottom`（`data-morph-id="bar-bottom"`），进入正文页时移出画外收起，完成影院级开幅。

## 三、无框排版原子类与矢量裁切

- **排版原子类**：
  - `.type-mega`（96px 巨幅宣言主标题）与 `.type-micro`（22px 眉题/口径微标），确保内页字号阶梯 ≥1.45×；
  - `.type-ghost-num`（168px 低不透明度虚影序号，做空间锚点而不抢正文）；
  - `.rule-hairline`（1px 发丝分割线）与 `.seal-mark`（朱红/主色印章式小标），替代笨重的圆角套娃卡片。
- **原生 OOXML 矢量裁切**：`visual_framing.apply_native_image_crop_shape` 新增 `diamond`（菱窗，`<a:prstGeom>`）、`semicircle-left`（左半月）与 `semicircle-right`（右半月，满包围盒贴边 `<a:custGeom><a:arcTo>`），与既有的 `rounded` / `arch` / `capsule` / `diagonal-left` / `diagonal-right` / `circle` 一同生成 100% 标准 ECMA-376 矢量裁切。

## 四、审美自检防线（非阻断建议）

- `flat-type-hierarchy`：正文 ≥40 字且含多档字号的内页，最大字号与正文基准比 <1.45× 时提示拉开层级。
- `excessive-font-families`：去除字重并豁免等宽代码/公式后，中文字体族 >2 或西文字体族 >3 时提示收敛。
- `random-accent-colors`：非图表/非图片/非 `!!` 动效图形出现 >2 组高饱和色相（OKLCH `C >= 0.08`，30° 环绕分桶）时提示收敛。
- `nested-card-boxes`：普通容器出现几何包含嵌套或单页 ≥6 张卡片时提示去框减负。
- `cramped-whitespace`：前景内容并集占比 >78% 或半边堆砌 >85% 文本框且超 220 字时提示释放留白（45–65% 刻意不对称留白绝不误报）。
- `rhythm-uniform-skeleton`：5 页及以上且全稿版型 ≤2 类或内页 ≥80% 同构时提示破局变奏。
- `ai_neon_warning`：渲染 PNG 中高饱和电青/蓝紫霓虹像素占比 ≥18% 时提示摒弃 AI 霓虹塑料风。

## 五、8 套高审美版式配方脚手架与压图真像素对比度实测（v3.2.0）

- **一键生成 9 分起跑线骨架**：使用 `python -X utf8 "<skill>/scripts/build.py" scaffold "<deck>" --plan plan.json`（或纯标准库 `scripts/scene_recipes.py --list` 查看全部 8 套配方），按需组合 `cover-dusk-push` / `editorial-push` / `xuan-rail-editorial` / `mist-gallery-focus` / `obsidian-arc-kpi` / `asym-compare` / `data-focus` / `finale-fade`，自动配置纯 Morph 跨页锚点、防折行眉题、统一右下角页码与无外图纯 CSS 光影降级，并透传原生图表、10 类图解与 OMML 公式。
- **压图/渐晕局部真像素对比度实测**：桌面 COM 或 Playwright 渲染出单页 PNG 后，运行 `python -X utf8 "<skill>/scripts/aesthetic_audit.py" "<render_dir>" --report "<deck>/dist/deck.first-draft.json" --pptx "<deck>/dist/deck.pptx" --compact`（或独立运行 `scripts/pixel_contrast.py`），自动对 `background_risks` 的 `manual_review` 区域做局部像素采样与 WCAG 2.x 实测，升级为 `pixel_pass` / `pixel_fail` 证据。
