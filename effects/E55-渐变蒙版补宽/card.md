# E55 · 渐变蒙版补宽

> 教程还原：@猫创PPT · https://www.douyin.com/video/7680747029841493925 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
春景湖畔满版；左侧白色渐变遮罩；绿色书法标题；文字清晰。命中3条即判定。

## 二、适用场景
适合：渐变蒙版补宽类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入矩形渐变，填充角度改为0 | `gradient(angle=0)` 左→右 |
| 2 | 光圈全部填充白色，右侧透明度100，左侧光圈向右拉 | stops 左白不透→右白透明，遮图片左缘 |
| 3 | 遮盖图片边缘无线条 | `line.fill.background()` |
| 4 | 加入文案 | 绿色书法「风沐青芜」+ 说明 |
| 5 | 图片加放大缩小动画与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变方向反 | stop 顺序错 | 左侧不透、右侧透明 |
| 图片拉伸变形 | 直接拉伸 | `pic_cover()` 等比裁切 |
| 渐变盖住文字 | 层级 | 渐变先插、文字后插 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变角度 | 0° | a:lin@ang=0 |
| 渐变宽度 | 620px | rect 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换春景；渐变改右侧；标题改黑色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
