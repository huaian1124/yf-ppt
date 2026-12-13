# 可编辑原生首稿（v2.15.0）

以 1920×1080 逻辑画布制作原生可编辑首稿。现场讲解和会后阅读用不同密度。保留来源、限制条件和用户指定模板。疑难版式按需查 [从材料到版面](aesthetic-mastery.md)。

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
  <p style="font-size:28px;color:var(--accent-text);">阅览室开放时间讨论</p>
  <h1 data-morph-id="question" style="font-size:104px;line-height:1.08;color:var(--text-primary);margin:20px 0 28px;">晚课结束后，还有多少人在读书？</h1>
  <p style="font-size:36px;color:var(--text-secondary);max-width:1450px;">先看两个阅览室的分时记录，再讨论闭馆时间。</p>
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

## 2. 从内容开始

- **字号**。在 1920×1080 画布下，正文、图表说明与关键限制 ≥28px（14pt），纯页码和非关键信息页脚建议 ≥22px（11pt）。标题可从 56–76px 试排。标点不落行首，不拆分数字和单位。材料太多时改句子、列宽或拆页，禁止缩小正文硬塞。
- **按材料编排**。先试最难页。比较用同轴图，查数用表，预算用算式，讲产品对准真实操作前后，人文保留原话和出处。标题写具体变化、问题或原文。按标题连读一遍，删掉没有依据的结论。没有数字时可以用定性证据。现场页把推导移到备注，独立阅读页保留必要解释。
- **层次**。公共对齐线和数据色跨页稳定，留白依内容决定。同类对照页允许重复。避免无意义编号、徽章、英文副标、默认三卡或统一面板。中英文按语义分隔。显式底色和 7 套色板按需选，正文与背景对比目标 ≥4.5:1，检查实际投影与图片叠字。
- **收尾**。回应开场的问题，保留必要的不确定性。行动、指标和引语必须有出处。下列是可选的 `smart_finale` 模式，`auto` 依据标题与载荷选择。若材料不支持，直接排原生文字与证据。多页稿不能只留通用致谢，业务评审写清待决事项。
  - **`decision`（业务汇报 / 立项评审 / 季度复盘）**：纯色净底 + 左拍板结论（顶部主色强调短线）+ 右 Apple HIG 发丝面板承载 **1–4 行真实行动**（`stagger:true` 逐行 `140 + row*130ms` 真交错，随境柔影；超 4 行报错、空清单阻断）；
  - **`defense`（答辩 / 竞赛 / 竞聘 / 职业规划）**：强相关行业真实意象 + 上半部核心主张 + 底部通栏 **1–3 项硬核指标记忆锚条**（`value`/`label` 均必填，保留数字 `0`，超 3 项报错）；
  - **`essay`** 用于作品、演讲或品牌分享。可以回到开场细节，保留作者原声。需要时用 `visual_essay_finale` 和 `parallax_pair`。
- **放映**。内容页可从 680–900 ms 的 Morph 起试。首稿用可编辑对象，建议控制在 12 MB 内。120 fps 是视频预设或待测目标，文件体积不能证明流畅度。视频可选 `video.py --preset 1080p120 --scrim-left 0.56`，按需使用 `--audit-text-box`。

## 3. 相邻可见页的原生动效

> 在相邻页复用同名可编辑主体（如 `data-morph-id="question"`），让位置、大小或裁切变化有阅读目的，避免只移动页码。下表是可选原语，题材不绑定特效。百叶 `blinds` 仅限首尾共 ≤2 次。

| 动效家族 | 可用场景 | 原生原语举例 |
| --- | --- | --- |
| **A. 剧场叙事 × Hub 下钻** | 商业汇报、产品三大卖点、城市/品牌发布、案例拆解 | `bookend_blinds`（首尾）+ `stage_anchor` + `accordion_deck`（末项 `side:"left"` 镜像）+ `depth_rail` + `parallax_frame` |
| **B. 极简工程 / 精密仪表** | 工科答辩、硬件/芯片、科研实验、数据架构 | `depth_rail(linear)` + `parallax_frame` + 局部 `orbit_ring` / `capsule_wave`（**不加折扇/花瓣**） |
| **C. 电影双幕 / 高燃路演** | 年度总结、发布会开场、战略宣言 | `cinema_curtain` + `ribbon_bar` + `parallax_frame(framed→full)` |
| **D. 东方折韵 / 策展画册** | 文旅、文化、教育演讲、设计作品集、职业规划 | `petal_bloom` + `folding_fan`（全稿出现 `<5` 页）+ `optical_lens` |
| **E. 谐波光圈 / 小组汇报** | 多章并行汇报、校园小组展示 | `aperture_rings` + `edge_rotor`（双态礼让） |

**HTML 属性**。默认 `morph`，`data-morph-id` 不叠入场。直通 `data-pptx-rot`、`data-pptx-shadow="deep-slot|lens-soft|text-subtle|fan-fold"`、`data-pptx-fill="slide-bg"`。`data-anim` 支持 `fade`、`cinema-fade`、`float-up`、`float-left`、`scale-in`、`barn-h`、`wipe`、`blinds-h`。

**`yf-deck.json` `motion_layers`（1 行调用，自动继承 OKLCH 主题色与随境柔影，默认 `z:"behind"`）**：
- **首尾 3D 百叶幕启/幕落**：`{"type":"bookend_blinds","dir":"vert|horz","dur_ms":1100}`（自动补齐 `mc:Ignorable="p14"`，限 P2 揭幕与终章落幕）
- **侧边极简虚线深度电梯轨**：`{"type":"depth_rail","side":"left|right","mode":"depth|linear","level":"hub|detail","progress":0.0}`
- **三幕主视觉舞台锚点**：`{"type":"stage_anchor","image":"assets/media/hero.png","state":"hidden|stage|corner|fullbleed","corner":"bottom_right"}`
- **底外预埋叠卡手风琴（末项支持 `side:"left"` 镜像）**：`{"type":"accordion_deck","state":"stowed|open","side":"right|left","count":3,"cards":[{"title":"...","body":"..."}]}`
- **正交轴全出血视差 & 框景扩满**：`{"type":"parallax_frame","image":"assets/media/scene.jpg","state":"off_right|off_top|framed|full","scrim_alpha":0.28}`
- **尾页原语示例，示例数值不可当成事实（`mode:"auto"|"decision"|"defense"|"essay"`）**：
  - 通用自动路由：`{"type":"smart_finale","mode":"auto","headline":"批准 Q3 研发预算并本周冻结接口","summary":"...","stagger":true,"actions":[{"action":"完成算力扩容审批","owner":"研发总监","due":"本周五","tag":"待拍板"}]}`
  - 答辩记忆锚快捷原语：`{"type":"defense_finale","line1":"立足现场工程","line2":"让每一步校准都有据可依","anchors":[{"value":"99.4%","label":"产线实测良率"},{"value":"-38%","label":"节拍耗时降幅"},{"value":"3 项","label":"已落地专利与样机"}],"identity":"申请人 · 学院/岗位","page_tag":"14 / 14"}`
  - 电影随笔高光尾页 + 零视频双层视差：`{"type":"parallax_pair","bg_image":"assets/media/sky.jpg","subject_image":"assets/media/plane.png","bg_offset":[-80,35],"fg_offset":[22,-16],"scrim_alpha":0.34}` · `{"type":"visual_essay_finale","pocket":"top_left|mid_left|low_left","line1":"九点下课，","line2":"我还想读完这一章。","tl":"夜读访谈","tr":"12 / 12","bl":"模拟引语","br":"东厅","stagger":true}`
- **东方折韵（仅家族 D 按需选用）**：`{"type":"petal_bloom","mode":"morph|single_slide","state":"closed|open","hole_ratio":0.22}` · `{"type":"folding_fan","corner":"bottom_right","state":"folded|open","blades":7,"radius":980}`
- **双幕推镜 / 胶囊浪 / 轮盘变焦 / 光圈拨轮**：
  - `{"type":"cinema_curtain","mode":"single_slide|morph","state":"closed|open","zoom_image":"assets/media/hero.jpg"}` + `{"type":"ribbon_bar","bounds":[360,540,1200,56],"alpha":0.18}`
  - `{"type":"capsule_wave","rects":[[120,620,380,140],[560,580,380,180]]}` · `{"type":"wheel_anchor","state":"center|left|right","rot":35}`
  - `{"type":"bg_dim","alpha":0.42}` · `{"type":"aperture_rings","mode":"locked|expanded|directory","outer_d":880}` · `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":[...]}` · `{"type":"optical_lens","image":"...","x":1278,"y":216,"w":524,"h":524,"shape":"circle"}` · `{"type":"orbit_ring","cx":1540,"cy":478,"d":566,"rot":45,"stroke_pt":0,"z":"behind"}` · `{"type":"gradient_scrim","direction":"left|right","span":0.60,"color":"151311","alpha":0.74}`

## 4. 8 种原生图表、表格与闭环验收

- **图表与改数联动**。在清单 `charts` 中填写 `id`、`box`、`categories` 和 `series`，用同页 `data-yf-native-chart` 标明位置；空图框补网页表格，正文用 `data-yf-value` 引用读数/差额，计数图用 `data-yf-count-source`（区分 `0`/缺测/闭馆），解读句用 `data-yf-review-source` 承接改数过时复查。详见[图表交付与数据引用](chart-delivery.md)。
- **交付检查**
  1. 用 `build.py first-draft` 构建。检查 `dist/deck.first-draft.json` 中的 `visible_pair_coverage`（含起点/终点/单位 `subject_pairs`）、`chart_integrity`（含快照 `value_diffs` 与 `stale_reviews`）、`background_risks` 和待复核页。静态稿/原模板单独核验可传 `verify_first_draft.py --delivery-mode static|template`。
  2. 用 `engine/scripts/verify_deck.py --html <deck>/dist/deck.html --out-dir <check> --skip-pptx` 检查最终网页：纯色页零额外渲染，仅照片/渐变/斜纹叠字或细线页按需采样局部最低对比度与调整方向。逐页导出 PPTX 的 PNG，运行 `scripts/aesthetic_audit.py <render_dir> --compact`。
  3. 看中文行尾、等宽数字列、细线与图例、原图裁切与阅读顺序，核实无障碍题名与替代说明。按实际可执行程序路径确认客户端（区分 PowerPoint 与 WPS `wpp.exe`），实测原生预览、快翻、回退与静态输出，列出兼容回退与未测项。
