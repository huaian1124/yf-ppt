# 电影级原生改版

用于明确要做电影级高刷、硬件发布或实景科研展示的宽屏 PPTX。先存一份完整的可编辑 16:9 底稿，按演示顺序整理章节、对象名称、组合和讲者备注，再用下面的流程生成副本。新稿可先走[可编辑 PPTX 工作流](create-deck.md)。为普通平滑过渡保留[原生 Morph 路线](morph-dynamic.md)。

需要跨页连续运动时走[全稿原生动态换页](native-motion.md)。需要生成内嵌影片时走[三式高刷视频素材](high-motion.md)。

## 选图与排版

- 内容页使用暗调、无标牌文字的实景 JPG 或 PNG，置于原生 `p:bg`。需要实景照片时，从设备和环境出发选图。卡片与背景分开，卡片采用 2 倍超采样、85%–88% 柔白、左上高光、冰蓝薄边，右上 148 px 粗体数字镂空后直接露出实景细节。
- 封面与封底使用低运动量、首尾位置和亮度接近的暗调实景视频。题头建议放在左上，脚本设置 `spc="160"`。主视觉使用独立透明硬件 PNG，不透明卡片为 `#0B1E36` 加 `#3B7AB8` 薄线。视频页保持前景静态，大面积填充用实色。
- 主色取 `#0F2942` 与 `#1D5B9B`，`#B83B2A` 只标关键变化。中文用 Microsoft YaHei UI，拉丁标题可用 Bahnschrift，读数和代码可用 Consolas。选图时检查文字污染，避免霓虹光圈、写死的全屏玻璃和扩散模糊阴影。
- 内容页正文和进度条须给镂空区域留白。虚线遇到标签必须分段。标题与持续存在的 `!!` 锚点保留位置感，内容按语义编为 2–5 组，组内保留可编辑对象。

## 素材与视频

先运行 `python "<skill>/scripts/setup_runtime.py" "<project>" --mode cinematic`，使用输出的解释器。视频需要带 libx264 的 FFmpeg 和 FFprobe，可放在 PATH 或显式指定绝对路径。以下命令在演示项目内执行。

```sh
python -X utf8 "<skill>/scripts/cinematic/assets.py" cutout --in 硬件暗底.png --out 主体.png
python -X utf8 "<skill>/scripts/cinematic/assets.py" glass --size 1680x880 --number 02 --out 镂空卡预览.png
python -X utf8 "<skill>/scripts/cinematic/video.py" --in 暗调源片.mp4 --out 封面.mp4 --poster 封面首帧.png
python -X utf8 "<skill>/scripts/cinematic/video.py" --preset 1080p120 --in 高刷源片.mp4 --out 封面高刷.mp4 --poster 封面高刷首帧.png
```

| 档位 | 内嵌分辨率与帧率 | H.264 Main 级别 | 最大平均码率 | VBV 缓冲 | GOP |
| --- | --- | --- | --- | --- | --- |
| `720p60`（默认） | 1280×720，60 fps | 4.0 | 2 Mbps | 4 Mb | 30 帧 |
| `1080p120`（紧凑） | 1920×1080，120 fps | 5.1 | 3 Mbps | 6 Mb | 60 帧 |
| `1080p120-hq`（高画质） | 1920×1080，120 fps | 5.1 | 16 Mbps | 12 Mb | 60 帧 |

- 暗底抠图从四边扩张，保留内部闭合暗部，再提取外轮廓、腐蚀后最大连通体，并通过距离变换给边缘去黑边。主体贴边、与外部暗底连通或有多个分开的部件时，先整理输入暗底或提供人工修好的透明 PNG。使用蒙版合成到明暗两种底色，检查是否误抠内部和漏掉外轮廓。
- 视频可读源片，也可用 `--in - --raw` 从标准输入读取与所选档位尺寸、帧率一致的 RGB24 帧。各档位均用 `libx264`、`fastdecode`、yuv420p、零 B 帧和 faststart，无音轨。默认及紧凑高刷档采用 CRF 23 和较低的初始 VBV 占用，高画质档采用 CRF 18 和 12 Mbps 的编码峰值，为纹理和快速运动留出码率。
- 想保留原生 120 fps 运动细节，使用原生 120 fps 或更高帧率的素材。FFmpeg 会为低帧率输入复制帧来达到设定帧率。 [FFmpeg 帧率转换](https://ffmpeg.org/ffmpeg-filters.html#fps-1)
- FFprobe 核验码流、帧率和码率，默认及紧凑高刷档的单段文件须小于 1500 KB，高画质档须小于 10 MB。默认档的四秒素材优先控制在约 700 KB，超出预算可缩短片长或减少画面运动与纹理。脚本从已编码视频解出 1920×1080 首帧。构建时从 MP4 实际规格识别档位，可在同一份 PPTX 中按页混用。

## 配置对象与放映

页码按演示顺序从 1 开始。素材相对 JSON 目录，`box` 用 1920×1080 基准的 `[x,y,w,h]`。对象选择器支持 PowerPoint 选择窗格中的唯一名称或对象 ID。以下配置需要底稿有对应的对象和原生数据。

```json
{
  "slides": {
    "1": {
      "chapter": "开场",
      "video": "封面.mp4",
      "poster": "封面首帧.png",
      "opaque_panel": "深蓝容器",
      "kicker": "短题头",
      "cutout": {"asset": "主体.png", "box": [1100, 260, 660, 480], "alt": "风速传感器"}
    },
    "2": {
      "chapter": "测试",
      "background": "实验场景.jpg",
      "glass": {"box": [84, 80, 1752, 920], "number": "01"},
      "kicker": "结果题头",
      "avoid": ["进度条"],
      "fonts": {"样本读数": "Consolas"},
      "motions": ["指标组", "证据组"],
      "tables": ["参数表"],
      "charts": {"双轴图": {"secondary": [1], "hide_legend": true}},
      "dividers": [{"y": 920, "span": [140, 1760], "labels": ["数据来源"]}]
    },
    "3": {
      "chapter": "测试",
      "background": "实验场景.jpg",
      "glass": {"box": [84, 80, 1752, 920], "number": "01"},
      "motions": ["指标组", "证据组"]
    }
  }
}
```

- 已从图片铺满画布的底稿，可用 `replace_background` 指定移除那张原生图片。新增卡片在原生背景上、原稿内容下。其 `!!章节玻璃卡` 可跨页匹配，需要其它对象连动时为相邻页的同类型形状设同名 `!!` 锚点。字号和段落留白先在底稿确定。字重用够粗的无衬线，必要时通过 `glass.font` 显式选择授权字体文件。
- **1080p 120fps 预烘焙羽化暗角（推荐替代实心黑箱）**：调用 `scripts/cinematic/video.py --preset 1080p120 --scrim-left 0.56` 直接将左羽化透明暗角预烘焙进 MP4 帧与首帧 PNG，既在 120Hz 放映下零前景半透明重绘掉帧，又保持画面全幅通透与全时长高对比护字；`native.py:movie()` 支持传入 `delayed_entrances` 将视频 `playFrom(0.0)` 与延迟文字淡入并行写入同一 `mainSeq`。
- 跨章在进入该页时用 750 ms 右向 Prism，`isContent=1` 让播放器分别处理内容与背景。同章用 550 ms `byObject` Morph。两类高级转场都有 `mc:Fallback` 快速淡化。视频页的 `p:cMediaNode` 静音并无限重复，`playFrom(0.0)` 在主时序开始时触发，首帧独立挂到视频对象上。单页入场固定 280 ms、`decel=100000`，只选需要入场的顶层内容组。指定页会重做转场和页内时序。
- `avoid` 列出进度条等与文字同样需要避让镂空的对象。这些对象和 `kicker` 不放进 `motions`。虚线默认避让所穿过的顶层文字区，`labels` 可加指定对象。若已有同位置的原生连接线，`dividers[].replace` 填原连接线名称，避免重叠。
- 三线表删掉 `tableStyleId`，用原生单元格边框保留表头顶线、表头底线及表底线。图表 `secondary` 用从 0 开始的系列下标，支持分类轴折线、面积或纵向柱形图，至少各留一条主、次轴系列。已有同样的双轴配置可复用。修改写到 `chart_part._element`，保存后重开图表，核对数值轴、图例、系列缓存及工作簿。

## 构建与验收

```sh
python -X utf8 "<skill>/scripts/cinematic/build.py" --in 原稿.pptx --config 电影级.json --out 电影级.pptx --report 验收.json --render-dir 逐页预览
```

构建前保留源包，成品换名。脚本核对文本顺序及内容、表格、图表数据、嵌入工作簿、备注、页序与隐藏状态，并回读媒体的尺寸、帧率、码率、首帧和时序。需要完整的 Office 2021 Schema 核验时，在 Windows 用 `--schema-dll` 传入 Open XML SDK 2.20.0 包内的 `lib/net46/DocumentFormat.OpenXml.dll`。 [Open XML SDK](https://www.nuget.org/packages/DocumentFormat.OpenXml/2.20.0)

`--render-dir` 使用 LibreOffice 导出包含隐藏页的临时 PDF，再以 PyMuPDF 转成 1920×1080 PNG。成品保留原来 `show="0"` 的隐藏标记。交给独立视觉审查者逐页看遮挡、对齐、底层细节、视频海报、表格与图表，并记录 `PASS` 或 `FIX`。对 `FIX` 在源稿或配置中改动后重新生成并复检。报告中的 `video.fps` 是内嵌码流帧率。交付前在目标 PowerPoint 的放映模式核对转场、循环和掉帧情况。选择高刷档需核对目标机器的 H.264 Level 5.1 解码能力与显示器刷新率。 [PowerPoint 播放兼容建议](https://support.microsoft.com/en-us/powerpoint/tips-for-improving-audio-and-video-playback-and-compatibility-in-powerpoint)

转场与原生视频结构依据 [Microsoft Prism](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/79f003b6-811b-4225-a0f6-30a3b58d663d)、[Microsoft Morph](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/68d26d78-f7f5-47ab-835d-4e6c82ff39f0) 和 [python-pptx 视频对象规范](https://github.com/scanny/python-pptx/blob/master/docs/dev/analysis/shp-movie.rst)。
