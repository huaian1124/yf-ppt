# 三式 1080p 120 fps 视频素材

只在明确需要视频层时用本页。需要逐页原生联动和可编辑对象时，走[全稿原生动态换页](native-motion.md)。

适用于影像占主导的开场、章节卡和对照页。三种动效直接计算每帧，在 1920×1080 画布生成 4 秒、480 帧的静音循环视频。视频作底层，标题、正文和讲者备注留在原生 PPTX 中。章节之间可沿用[电影级原生改版](cinematic.md)的棱柱和 Morph。

## 按镜头选用

| 动效入口 | 镜头做法 | 使用位置 |
| --- | --- | --- |
| rings | 把同一张图切进三层四分瓣圆环，各层错相旋转，整体放大，再回到起点。分隔缝和明暗差让观众看清层次。 | 有明显主体的开场。需要把圆环拆成目录时，续用[原生分瓣圆窗](group-report.md)。 |
| spotlight | 光点从一条细线下端左右摆动，暗场逐渐展开到全景，再回到局部。留出一侧放原生标题。 | 从局部线索带入章节主场景。 |
| window | 固定带切角的前景边框，两张景图作小幅错向旋转和平移，用弧形幕片扫过画面换景。 | 相同场所的时段对照。两图的视角、地平线和主体位置越接近，切换越连贯。 |

逐段看三条片例。暴富约 1.12–2.60 秒放大并转动分瓣，约 5.88 秒把同一轮廓拆成目录。山海约 0.53–4.25 秒用摆光从暗中探到局部，约 8.51 秒进入铺满画幅的议程。秋时第十二夜约 8.40 秒进入目录，约 13.43–21.83 秒保留瓦檐边框切换树景。样稿采用原创海岸图片、原创文字与重新编写的时序。[暴富片例](https://www.douyin.com/video/7703100347229172665) · [山海片例](https://www.douyin.com/video/7690267013939628105) · [秋时第十二夜片例](https://www.douyin.com/video/7707271830504304998)

## 生成视频和可编辑样稿

使用 cinematic 模式初始化后的 Python，准备含 libx264 的 FFmpeg 及 FFprobe。工具不在 PATH 时用 --ffmpeg 和 --ffprobe 传绝对地址。[依赖说明](cinematic.md#素材与视频)

```sh
python -X utf8 "<技能>/assets/high-motion/build_example.py" --out-dir "<样稿目录>"
python -X utf8 "<技能>/scripts/cinematic/motion.py" --effect rings --image "礁岸.jpg" --out "圆环.mp4" --poster "圆环首帧.png"
python -X utf8 "<技能>/scripts/cinematic/motion.py" --effect spotlight --image "晨光.jpg" --out "摆光.mp4" --poster "摆光首帧.png"
python -X utf8 "<技能>/scripts/cinematic/motion.py" --effect window --image "礁岸.jpg" --image "晨光.jpg" --out "换景.mp4" --poster "换景首帧.png"
```

视频输出使用 1080p120-hq 高画质档、H.264 Main 5.1、yuv420p、无音轨，并从已编码 MP4 读取 1920×1080 首帧。脚本逐帧检查连续时间戳和总片长。用 MP4 和首帧填入电影级配置里的 video 和 poster，保留原生 opaque_panel 和 kicker。用 build.py 生成新 PPTX 并回读媒体、文字与备注。[配置与验收](cinematic.md#配置对象与放映)

替换图片时，预留干净的文字区，检查亮暗变化和循环接缝。给答辩正文保留稳定的视觉重心，快速遮罩用于开场与章节过渡。项目写明码流分辨率和帧率。目标设备的解码、PowerPoint 或 WPS 播放和屏幕刷新率另行试放确认。

帧号驱动的时间取样与跨页同名对象匹配可参照这两个开源项目。转码沿用项目既有的 FFmpeg 管线。[Remotion](https://github.com/remotion-dev/remotion) · [Morph Motion PPTX](https://github.com/SorenWang/morph_motion_pptx_skill) · [FFmpeg](https://github.com/FFmpeg/FFmpeg)
