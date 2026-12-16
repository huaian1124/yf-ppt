# 原生翻页库

在目标页的 `motion_layers` 里写一项，源页保持为空。将目标页的 HTML 切换标记设为 `morph`，讲稿或内容不需要搬进图片。构建时从上一张可见页开始配对。原生层只输出到 PPTX，网页不模拟这套几何。

```json
{"type":"page_turn","style":"scroll","box":[584,140,1240,800],"ink":"674435","accent":"BB955E","paper":"F6F1E5","z":"front","dur_ms":1380}
```

不指定 style 时传入 scene。例如 `{"type":"page_turn","scene":"detail","box":[480,310,720,440],"z":"front"}`。场景有 opening、chapter、culture、detail、comparison、process、closing，按顺序避开最近两次。不要为了凑种类频繁切风格。一个章节沿用材料、色调与阅读方向，只在内容关系改变时换手法。

| style | 形态 | 适用关系与留白 |
|---|---|---|
| gate | 银幕开幅 | 上下幕边退开，横向全景从中线出现 |
| scroll | 双轴展卷 | 横卷、作品揭示，两边给轴帽留足空间 |
| fold | 书脊翻叶 | 双页互换，文字置于书页上层，避开中缝 |
| diagonal | 斜面交接 | 两人或两类观点交接，净区放在中间 |
| diamond | 菱窗归正 | 章前图形朝共同中心归位 |
| orbit | 分环拨转 | 目录拨动，中心文字保持可读 |
| ripple | 月晕扩散 | 围绕一个静止焦点逐层扩散 |
| leaf | 折扇舒展 | 同源分支从底部共同支点打开 |
| path | 路线接力 | 固定四个节点，从第二站走到第三站 |
| focus | 局部圈读 | 用四角框读同一画面中相邻细节 |
| panels | 分栏让位 | 三栏从左侧重点过渡到右侧重点 |
| bars | 错落生长 | 节奏示意，真实数值另用原生图表 |
| scan | 光带掠过 | 微光经过标题，避免压住正文 |
| brush | 笔锋横写 | 多股向右展笔，适合落款与收尾 |
| comb | 梳齿推进 | 竖片沿同一中轴依次改变长短 |
| type | 题字疏合 | 必传 text，适合 2 至 10 个汉字。字距改变，不要另写一遍 |

box 是设计画布的左、上、宽、高，两页均要预留位置。z 默认为 behind，front 只用于留好空位的框线、遮幅和短题。reverse 为 true 时反向。显式 dur_ms 优先于页面时长，否则保留原有 Morph。原生插值由播放端决定，折页与笔触为矢量近似。

查看 `quality.motion_review.picture_motion_pages`、`longest_picture_run` 和逐对 `turns`。统计覆盖具名对象，包括不是最大对象的图片。固定原位叠化不算位移。未命名图的自动匹配和实际闪烁需要放映复核。若图片连续运动，优先让文字、纸面或分栏接手。出现突兀中段时先固定一个视觉参照，再收小位移、转角和缩放，仍突兀就换动作。

## 纯 Morph 空间运镜（v3.1.0）

全稿坚持纯净 `p159:morph`，**严禁**引入 PowerPoint 预设花哨转场（禁 `page-curl`/`peel`/`curtains`/`doors`/`gallery`/`flip`/`switch`）。空间推进优先使用 [空间运镜手册](spatial-morph.md) 中的 5 种纯 Morph 镜头语言：电影推镜头（`data-morph-id="scene-bg"` 全幅图保留原生图片不折叠进 `<p:bg>`）、进度锚轨（`.morph-rail-track`/`.morph-rail-thumb`）、画廊景深滑移（`.morph-gallery-card`）、弧形表盘旋进（`.morph-arc-dial`）与宽银幕开合遮幅（`.cinema-bar-top`/`.cinema-bar-bottom`）。
