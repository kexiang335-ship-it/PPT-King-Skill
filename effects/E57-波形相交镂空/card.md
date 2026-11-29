# E57 · 波形相交镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7593959591173910705 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
波形边界白色半透明幕；金色THANKS大字；花卉背景；2026 TRAVEL DIARY。命中3条即判定。

## 二、适用场景
适合：波形相交镂空类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 矩形只管拉大，再插入波形，把它旋转拉大，拖动黄点调整弧度 | `arc_band()` 24 段采样波形 + 矩形组合 |
| 2 | CTRL同时选矩形和波形合并形状相交 | `polygon()` 直接画相交后的波形边白幕（custGeom） |
| 3 | 插入文本，再次选中它们合并形状组合，填充白色透明度10 | 白幕半透明 + 黑/渐变 THANKS 文字 |
| 4 | 插入图片置于底层 | 花卉图置于底层 |
| 5 | 放大缩小动画与上一动画同时持续8秒，再加其他文案 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 波形相交不可写 | 无布尔 API | `wave_mask()` 折线 custGeom 直接画相交形 |
| 白色透明度过高看不见 | 10% 太淡 | alpha=88 保可见 |
| 花图带字幕 | 教程帧底部 | 只裁画布内花区 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样 | 24 段 | custGeom 点数 |
| 白幕透明度 | 88% | a:alpha 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换背景图；波形改双波；标题改白色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
