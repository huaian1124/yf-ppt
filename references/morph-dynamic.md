# 原生平滑改版

适用于现有 PPTX 的答辩、汇报与路演动效改版。用少量同名元素串联相邻页，用统一的页内节奏保留讲稿层次。文字、讲者备注、原生图表、页序和隐藏属性以原稿为准。[PowerPoint 同名对象匹配规则](https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks)

## 第一步 诊断原稿

先看[分镜与对照](native-motion.md#从参考到分镜)。当原稿已有连续联动却显得单调时，用 `verify_first_draft.py` 的 `quality.motion_review` 和逐对 `focus` 找出连续换图与同向重复，再按题句、画框、图像细节和对照关系调整。保留明确指定的连续运镜。

项目缺依赖时运行 `scripts/setup_runtime.py <项目目录> --mode morph`。以下命令使用初始化给出的 Python，从演示项目目录执行。用真实路径替换 `<skill>`。

```sh
python -X utf8 "<skill>/scripts/morph/diagnose.py" --in 原稿.pptx --out 原稿诊断.json
```

| 诊断项 | 判断 |
| --- | --- |
| 切换时长 | 显式时长少于 500 ms 时观感通常不明显。只有 `spd="fast"` 时记录快档交由播放器解释。 |
| 切换类型 | 三种及以上容易打断连贯性。查看整稿统计和每页类型。 |
| 位图背景 | 诊断列出图片背景和近满版图片。放大确认光环、色块、标签是否画在图上，再圈选清理区域。 |
| 页内动画 | 原稿一页超过六个入场、同组间隔少于 100 ms 或混用效果时，先精简节奏。 |
| 组合层级 | 从对象 ID、名称和组深度识别页脚、卡片底板及已有 `!!` 锚点。用选择窗格复核。 |

## 第二步 准备干净素材

```sh
python -X utf8 "<skill>/scripts/morph/clean_bg.py" --in 旧背景.png --regions 区域.json --out 净底.png
python -X utf8 "<skill>/scripts/morph/tight.py" --in 旧背景.png --regions 区域.json --threshold 18 --out 局部净底.png
python -X utf8 "<skill>/scripts/morph/prep_assets.py" --config 图片映射.json
python -X utf8 "<skill>/scripts/morph/ring.py" --out 青紫光环.png
```

- `区域.json` 示例为 `[{"rect":[1530,28,230,110]},{"ellipse":[1730,152,120,80]}]`。矩形为左、上、宽、高，椭圆为中心和半径。区域外每 8 px 采样，用四阶二维多项式最小二乘拟合。矩形边缘羽化 120 px，椭圆在归一化半径 1.0–1.15 内过渡。混合区域叠加 σ=0.6 的细噪点。局部模式按最大通道残差取掩膜，膨胀 31 px 后高斯羽化，限制在圈选区域内。
- `prep_assets.py` 接受任务数组。每项写 `mode`、`src`、`old_bg`、`out`。校正用 `"mode":"correction"`，另给 `new_bg`，按 `clip(原图 + 干净背景 − 原背景)` 计算。抠图用 `"mode":"cutout"`，透明度为 `clip((最大通道差 − 5) / 22, 0, 1)`，颜色为 `(原图 − (1−α)·原背景) / max(α, 0.02)`。背景可用同尺寸文件路径，也可用 `{"path":"整页.png","xy":[左,上]}` 裁到同一位置。输出 PNG，抠图保留 RGBA 透明通道。
- 光环以 2400×1680 制作并缩为 1800×1260。内部柔光不透明度 .10、模糊 60 px，中层光晕宽 70 px、模糊 34 px，主环宽 22 px，配外细线和高光。颜色沿极角横跨青绿 `(70–110,205–220,185–200)` 与淡紫 `(120–150,130–165,230–245)`。用 `--green`、`--purple` 改颜色或用 `--size` 改宽度。插入时锁定源图比例。
- 用净底替换烘焙过装饰的背景。保留原文字在原生对象中。将抠好的封面和结尾主图放在光环上层。背景校正依赖可对齐的旧底和净底，先确认清理边缘、接缝和主图透明度。

## 第三步 配置与生成

都按文件实际页序编号，页码键含隐藏页。 `total_pages` 按可见页计数。路径相对配置文件。选择器可用原稿的 `cNvPr id` 或页内唯一对象名。以下展示配置格式，值按诊断结果填写。

```json
{
  "input": "原稿.pptx",
  "total_pages": 14,
  "dark_slides": [1, 7, 14],
  "durations": {"2": 1200, "14": 1200},
  "ring": {
    "asset": "青紫光环.png",
    "default": [1790, -120, 840],
    "variants": [[0, 0, -12, 1], [-45, 12, -4, 1.05], [30, -8, -17, 0.96], [-20, 6, -8, 1.02]],
    "override": {"1": [1530, 470, 1650, -20], "7": [1700, -150, 1050, -7], "14": [1520, 520, 1700, -24]}
  },
  "pill_shape_id": {"default": "6", "1": "9", "14": "8"},
  "footer_group_name": "页脚说明与页码",
  "card_bases": {"2": "电机参数卡片底板", "3": "主控模块底板", "4": "规格卡片底板"},
  "anchors": {"default": {"!!标题短线": "标题装饰线"}},
  "images": {"1": {"封面主图": "封面透明主图.png"}},
  "backgrounds": {"default": {"asset": "浅色净底.png", "picture": "满版背景"}, "7": "深色净底.png"},
  "exclude_entrance": {"default": ["标题组"]},
  "click_mode": false
}
```

原生背景可直接用文件名。旧底是图片对象时指定 `picture`，替换该对象的图片关系。已有 `!!` 名会复用，也可用 `anchors` 显式匹配，组合内的对象换算到幻灯片坐标后移到原组合前。含剪切的组合须先整理。缺省生成 `!!光环`、`!!页脚线`、`!!进度条`，有显式位置时可用 `title_rule` 写 `[左,上,宽,高]` 添加短线。胶囊和页码沿用原稿文字，深色主卡只配给有语义关联的相邻页。

光环位置为 `[中心 x, 中心 y, 宽度, 旋转角]`，初始角度可省略，以 0° 起算。按页码对 `variants` 取余，应用 `[dx, dy, 旋转角增量, 缩放]`。正文示例约 −4° 至 −17°，缩放以 ±5% 为度。 `override` 直接指定本页最终位置。明暗交界适量移动或放大光环。把原生胶囊从封面移到正文标签区，标题保持原位，由页间切换承担渐变。

普通页 1000 ms，进入首张正文页和结尾页各 1200 ms，`durations` 可覆盖。页脚基线和页码应保持稳定。进度条由青 `0C8D80` 渐变到紫 `7C83E6`，按可见页进度变化。封面从约 2.5% 起，结尾拉满后淡出。隐藏页沿用上一张可见页进度。需逐条讲解时用 `--click-mode`。增加目录或章节过渡页须经用户确认。

```sh
python -X utf8 "<skill>/scripts/morph/build.py" --in 原稿.pptx --config morph.json
python -X utf8 "<skill>/scripts/morph/verify.py" --orig 原稿.pptx --new 原稿_平滑动态高级版.pptx --out 验收.json --render-dir 渲染
```

默认输出 `<原名>_平滑动态高级版.pptx`。构建器先验收临时成品，再替换成品路径。输出路径必须与原稿不同。

## 写入规则

```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
    <p:transition spd="slow" p14:dur="1000"><p159:morph option="byObject"/></p:transition>
  </mc:Choice>
  <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
</mc:AlternateContent>
```

- 从页面删除旧 `p:transition`、`p:timing` 和顶层兼容包装中的旧动效分支。保留与动效无关的兼容内容。根节点声明 `mc` 和 `p14="http://schemas.microsoft.com/office/powerpoint/2010/main"`。顺序为切换兼容包装、时间线、`p:extLst`。[Microsoft Morph XML 规范](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/68d26d78-f7f5-47ab-835d-4e6c82ff39f0)
- 时间线骨架为 `p:timing/p:tnLst/p:par/p:cTn(id=1,tmRoot)/p:childTnLst/p:seq(concurrent=1,nextAc=seek)/p:cTn(id=2,mainSeq)`。自动组的 `cTn(id=3)` 同时声明 `delay=indefinite` 与 `evt=onBegin, tn=2`，内层为 `cTn(id=4)`。对象用 `withEffect`、`presetID=42`、`presetClass=entr`。设置可见的时长为 1 ms。入场同时执行 `filter=fade, transition=in` 和位置动画，时长 600 ms。 `ppt_x` 保持 `#ppt_x`，`ppt_y` 从 `#ppt_y+0.03` 到 `#ppt_y`，`decel=100000`。首个延迟 150 ms，后续间隔为 `min(110, floor(1100 / (n−1)))` ms，单对象用首个延迟。逐条模式用 `clickEffect`。上一页和下一页事件绑定 `sldTgt`。时间线 ID 页内递增，`spid` 指向目标 `cNvPr`，只给含文字的 `p:sp` 写 `bldP grpId="0" animBg="1"`。
- 按 y 坐标以 250000 EMU 分行，再按 x 从左至右。入场跳过所有 `!!`、满版背景、标题及标题组。16:9 标准稿跳过 y ≥ 6200000 EMU 的页脚，其他画幅按高度等比例换算。结尾进度条只做随转场之后的退出淡出。
- 新 `cNvPr id` 与图片 `rIdN` 取本页各自最大值加一。图片关系 `Type` 结尾为 `/image`，标准幻灯片部件的媒体目标为 `../media/xxx`。层级为背景、光环、其他内容，胶囊在光环上层，进度条紧随页脚线。1920×1080 设计换算到 12192000×6858000 EMU 时 1 px 等于 6350 EMU。 `rot=round((deg mod 360)×60000)`。
- 清理没有 XML 引用的图片关系，以及所有关系部件均未引用的 `ppt/media` 文件。保留仍使用的图片字节。包首条为 `[Content_Types].xml`，以 ZIP_DEFLATED 压缩。

## 交付验收

1. 用实际成品确认 Python 可以打开。页数、顺序、隐藏属性和画幅一致。
2. 验证 slide、notesSlide、chart 和关系等所有 XML 可解析。
3. 对每个部件用 Counter 比较 `a:t`，文案差异为零。
4. 逐项确认关系 ID 有定义、内部目标存在。
5. 同页 `!!` 唯一且位于幻灯片层，相邻可见页至少三个同名同类锚点。
6. 用 LibreOffice 渲染全部页面，逐页目视核对裁切、错位、文字、色差和字体。
7. 区分静态渲染、XML 验收和实际放映。LibreOffice 只能用于这里的静态验收，真正的平滑运动用 PowerPoint 放映验证。新版 WPS 的表现以实际版本为准。[PowerPoint 兼容版本](https://support.microsoft.com/en-gb/powerpoint/training/use-the-morph-transition-in-powerpoint) · [WPS 平滑功能](https://plus.wps.cn/blog/p123154.html)

交付时列明实际页数、隐藏页、各项结果、截图路径和验证软件。推荐 PowerPoint 2019、Microsoft 365 或支持平滑的较新 WPS。无法播放平滑的兼容版本使用淡入回退。维护时保留 `!!` 对象名称、对象类型和幻灯片层级。根据实际结果说明清理了多少关系、媒体及体积变化。额外目录页、逐条点击和跨页卡片链按用户选择执行。

常见问题先查锚点是否两页同名、类型是否相同和有无组合，再查切换顺序、命名空间及图片关系。正文标题强行配对、局部图片底色不一致、同一秒内安排过多动画都会影响放映观感。
