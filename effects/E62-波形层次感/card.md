# E62 · 波形层次感

> 教程还原：@猫创PPT · https://www.douyin.com/video/7579487435438024378 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
左侧山景被波形边界裁切；右侧半透明白幕与双层描边；绿色 My Holiday 标题；白色背景层次感。命中3条即判定。

## 二、适用场景
适合：波形层次感类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 青春没有售价，矩形创造神话 | 白底 + 满幅矩形概念 |
| 2 | 插入曲线，曲线随意走，闭合曲线，按住CTRL加选上矩形合并形状相交 | `wave_clip_points()` 采样闭合曲线 → `polygon()` 画波形照片裁片 |
| 3 | 实线白色透明度90，再加个左阴影，模糊20，距离5磅 | 白幕 `alpha=10` + `shadow()` 左阴影 |
| 4 | 同时按住CTRL加shift水平复制两个形状，颜色一调整，层次感就出现 | 波形边界叠三层（深绿/浅绿/白），层间偏移6px |
| 5 | 加入图片和文案，图片置于底层 | 青山图置底，右侧绿色「My Holiday」+ 英文说明 |
| 6 | 给图片添加放大动画，与上一动画同时持续时间6秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 曲线闭合相交不可写 | python-pptx 无布尔 API | `wave_clip_points()` 采样闭合曲线直接画相交终态 |
| 阴影方向相反 | direction 单位搞错 | 左阴影用 16200000（270°） |
| 白幕过实盖住照片 | alpha 参数写反 | alpha=10 表示 10% 不透明 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样点 | 37 | 点列长度 |
| 阴影 | 20/5 | blurRad/dist 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换雪山/海边；波形改双S；标题换金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
