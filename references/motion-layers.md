# 原生动效选型与参数

优先按上下页内容选[原生翻页库](page-turns.md)的 `page_turn`。它在目标页声明一次，前页与目标页共享原生对象，适合不搬动图像的翻页。

仅在需要组合额外动效时查阅。根据材料选择，先让观众认得跨页主体。示例中的数字和承诺均为虚构。

| 动效家族 | 可用场景 | 原生原语举例 |
| --- | --- | --- |
| **A. 剧场叙事 × Hub 下钻** | 商业汇报、产品三大卖点、城市/品牌发布、案例拆解 | `bookend_blinds`（首尾）+ `stage_anchor` + `accordion_deck`（末项 `side:"left"` 镜像）+ `depth_rail` + `parallax_frame` |
| **B. 极简工程 / 精密仪表** | 工科答辩、硬件/芯片、科研实验、数据架构 | `depth_rail(linear)` + `parallax_frame` + 局部 `orbit_ring` / `capsule_wave`（**不加折扇/花瓣**） |
| **C. 电影双幕 / 高燃路演** | 年度总结、发布会开场、战略宣言 | `cinema_curtain` + `ribbon_bar` + `parallax_frame(framed→full)` |
| **D. 东方折韵 / 策展画册** | 文旅、文化、教育演讲、设计作品集、职业规划 | `petal_bloom` + `folding_fan`（全稿出现 `<5` 页）+ `optical_lens` |
| **E. 谐波光圈 / 小组汇报** | 多章并行汇报、校园小组展示 | `aperture_rings` + `edge_rotor`（双态礼让） |

**HTML 属性**。默认 `morph`，`data-morph-id` 不叠入场。直通 `data-pptx-rot`、`data-pptx-shadow="deep-slot|lens-soft|text-subtle|fan-fold"`、`data-pptx-fill="slide-bg"`。`data-anim` 支持 `fade`、`cinema-fade`、`float-up`、`float-left`、`scale-in`、`barn-h`、`wipe`、`blinds-h`。

## 收尾与实播

- `decision` 保留 1–4 项行动及其期限和负责人，`stagger:true` 可错开放映。内容多就拆页。
- `defense` 保留 1–3 个有依据的关键数字和身份行。`essay` 配合 `visual_essay_finale`、`parallax_pair`，选有留白的真实素材。
- 百叶只用于首尾。视频背景另见[高刷视频](high-motion.md)，`video.py --preset 1080p120 --scrim-left 0.56` 可配 `--audit-text-box` 核验文字区。

## 配置 motion_layers

写入 `yf-deck.json` 的对应页。默认 `z:"behind"`，继承主题色和阴影。

- **首尾 3D 百叶幕启/幕落**　`{"type":"bookend_blinds","dir":"vert|horz","dur_ms":1100}`（自动补齐 `mc:Ignorable="p14"`，限 P2 揭幕与终章落幕）
- **侧边极简虚线深度电梯轨**　`{"type":"depth_rail","side":"left|right","mode":"depth|linear","level":"hub|detail","progress":0.0}`
- **三幕主视觉舞台锚点**　`{"type":"stage_anchor","image":"assets/media/hero.png","state":"hidden|stage|corner|fullbleed","corner":"bottom_right"}`
- **底外预埋叠卡手风琴（末项支持 `side:"left"` 镜像）**　`{"type":"accordion_deck","state":"stowed|open","side":"right|left","count":3,"cards":[{"title":"...","body":"..."}]}`
- **正交轴全出血视差 & 框景扩满**　`{"type":"parallax_frame","image":"assets/media/scene.jpg","state":"off_right|off_top|framed|full","scrim_alpha":0.28}`
- **尾页**（`mode:"auto"|"decision"|"defense"|"essay"`）
  - 通用自动路由　`{"type":"smart_finale","mode":"auto","headline":"批准 Q3 研发预算并本周冻结接口","summary":"...","stagger":true,"actions":[{"action":"完成算力扩容审批","owner":"研发总监","due":"本周五","tag":"待拍板"}]}`
  - 答辩记忆锚快捷原语　`{"type":"defense_finale","line1":"立足现场工程","line2":"让每一步校准都有据可依","anchors":[{"value":"99.4%","label":"产线实测良率"},{"value":"-38%","label":"节拍耗时降幅"},{"value":"3 项","label":"已落地专利与样机"}],"identity":"申请人 · 学院/岗位","page_tag":"14 / 14"}`
  - 电影随笔高光尾页 + 零视频双层视差　`{"type":"parallax_pair","bg_image":"assets/media/sky.jpg","subject_image":"assets/media/plane.png","bg_offset":[-80,35],"fg_offset":[22,-16],"scrim_alpha":0.34}` · `{"type":"visual_essay_finale","pocket":"top_left|mid_left|low_left","line1":"九点下课，","line2":"我还想读完这一章。","tl":"夜读访谈","tr":"12 / 12","bl":"模拟引语","br":"东厅","stagger":true}`
- **东方折韵（仅家族 D 按需选用）**　`{"type":"petal_bloom","mode":"morph|single_slide","state":"closed|open","hole_ratio":0.22}` · `{"type":"folding_fan","corner":"bottom_right","state":"folded|open","blades":7,"radius":980}`
- **双幕推镜 / 胶囊浪 / 轮盘变焦 / 光圈拨轮**
  - `{"type":"cinema_curtain","mode":"single_slide|morph","state":"closed|open","zoom_image":"assets/media/hero.jpg"}` + `{"type":"ribbon_bar","bounds":[360,540,1200,56],"alpha":0.18}`
  - `{"type":"capsule_wave","rects":[[120,620,380,140],[560,580,380,180]]}` · `{"type":"wheel_anchor","state":"center|left|right","rot":35}`
  - `{"type":"bg_dim","alpha":0.42}` · `{"type":"aperture_rings","mode":"locked|expanded|directory","outer_d":880}` · `{"type":"edge_rotor","state":"wing|rail","step":0,"side":"right","images":[...]}` · `{"type":"optical_lens","image":"...","x":1278,"y":216,"w":524,"h":524,"shape":"circle"}` · `{"type":"orbit_ring","cx":1540,"cy":478,"d":566,"rot":45,"stroke_pt":0,"z":"behind"}` · `{"type":"gradient_scrim","direction":"left|right","span":0.60,"color":"151311","alpha":0.74}`
