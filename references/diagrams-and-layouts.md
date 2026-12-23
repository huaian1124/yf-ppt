# 非对称版式、DOM Slot 与原生可编辑结构图解

按需查阅。旨在替代手算三套坐标（HTML / 图表 / 翻页）与拍扁成 PNG 的架构图/流程图，同时保持零重型外部依赖。

## 1. 6 套出版级非对称版式类（零强制按需使用）

已内置在 `deck_shell.py`，基于 `8px` 模数与 `--margin-x` / `--margin-y`，不强加卡片阴影或等宽三卡：

| 类名 | 结构比例与适用场景 |
| --- | --- |
| `.layout-asym` | `38fr 62fr` 非对称双栏（可加 `.is-reversed` 或改 `--asym-ratio`）：左侧叙事结论，右侧图表/图解/大图 |
| `.layout-focus-top` | 上方 `1fr` 主视觉/主图表 + 下方 `.focus-strip` 精炼结论带（带顶部细线分隔） |
| `.layout-bento` | 12 栏非等宽 Bento 网格：`.bento-main`（7 栏跨两行）+ 两块 `.bento-sub`（各 5 栏），天然避开三等宽卡 |
| `.layout-compare` | 双栏标尺对照，中列 `.compare-divider` 渲染 `1px solid var(--hairline)` 细竖线 |
| `.layout-timeline` | 等距横向里程碑槽位网格 |
| `.layout-pocket` | 全幅背景图上的纯净单侧文字口袋（可加 `.is-right` 靠右、`--pocket-w` 调宽） |

## 2. DOM Slot 单一坐标源

在 `yf-deck.json` 中，`charts[]`、`diagrams[]` 与 `motion_layers[]`（含 `page_turn`）均可**省略手写 `box`**，改为自动对齐 Chromium 实测 DOM 布局框：

- **图表**：HTML 放置 `<div data-yf-native-chart="c1"></div>`，清单省略 `box` 即可自动对齐；显式 `box` 仍兼容。
- **图解**：HTML 放置 `<div data-yf-native-diagram="d1"></div>`，离线网页自动填入等比 SVG 预览，PPTX 同位生成原生可编辑形状与连接线。
- **翻页层 / 动效层**：HTML 留白区标注 `data-yf-slot="turn-stage"`（或 `#id`），清单写 `"slot": "turn-stage"` 即可省略 `box`，构建时自动裁入画布并校验最小尺寸。

## 3. 4 种原生可编辑结构图解（`slides[].diagrams[]`）

自动继承 `load_deck_palette` 10 套色板、锁定 `<a:ea>` 中文字体、保证正文 `≥14pt` 与无阴影，支持可选 `morph_prefix`（如 `"!!diag-arch-"`）参与跨页 Morph：

```json
{
  "id": "arch1",
  "kind": "flow",
  "title": "端到端交付链路",
  "direction": "horizontal",
  "highlight": 1,
  "items": [
    {"tag": "01", "title": "材料核实", "body": "抽取事实、口径与边界"},
    {"tag": "02", "title": "矢量编排", "body": "DOM Slot 自动落位与图表联动"},
    {"tag": "03", "title": "成图复核", "body": "检查重叠、对比度与转场节奏"}
  ]
}
```

- `flow`：2–6 步横向或纵向流程链（`direction: "horizontal"|"vertical"`），带原生箭头连接线。
- `layers`：2–5 层技术/业务架构栈，每项含 `label` 与 `modules: [...]`。
- `matrix`：恰好 4 象限的 2×2 对比矩阵，可选 `x_label`、`y_label`，每项含 `title`、`body`、可选 `tag`。
- `timeline`：2–6 节点横向里程碑，每项含 `date`、`title`、`body`。
- 进阶 9 类（`architecture`/`funnel`/`cycle`/`tree`/`hub_spoke`/`swimlane`，以及 v4.9.0 新增 `strategy_house` 五百强战略屋、`quadrant` 二维战略象限、`harvey_matrix` 哈维球评估矩阵）均遵循同一 DOM Slot 与纯标准库 SVG / 原生 OOXML 双端同步机制。

## 4. 矢量保真与版面防撞自动门禁

- **CSS 线性渐变直出**：单层简单 `linear-gradient(...)`（无 `backdrop-filter`/阴影/滤镜）直接编译为原生 OOXML `<a:gradFill>` 矢量形状，复杂渐变自动回退 PNG。
- **原生 SVG 双轨嵌入**：内联 `<svg>` 同时保留 PNG 回退图与 Office 2019+/365/WPS 原生 `<asvg:svgBlip>` 矢量扩展，放大不虚且旧版兼容。
- **重叠与遮字检查**：`deck.first-draft.json` 的 `quality.layout_overlaps` 自动标出独立文本框部分重叠（`text-partial-overlap`）与前景填充翻页层遮字（`turn-occludes-text`，自动放行 `focus`/`ripple`/`diamond` 镂空框线）。
