# E63 · 波形镂空结尾

> 教程还原：@猫创PPT · https://www.douyin.com/video/7585920263545752881 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
绿色山野满版背景；中央 S 形波形白幕；大号斜体 THANKS 跨波形；右上 2025 小字。命中3条即判定。

## 二、适用场景
适合：波形镂空结尾类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，再插入一个波形，旋转拉大，拖动黄点调整弧度 | `wave_clip_points()` 生成放大后的 S 形波形边界 |
| 2 | 同时选中矩形和波形合并形状相交 | `polygon()` 直接画相交后的绿色波形照片裁片 |
| 3 | 加入文字，再选中波形和文字合并形状组合做镂空效果，填充白色透明度时无线条 | 右侧白幕 + 大号斜体 THANKS 跨波形镂空 |
| 4 | 插入图片置于底层 | 绿色山野图置底 |
| 5 | 放大动画与上一动画同时持续8秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 波形相交不可写 | python-pptx 无布尔 API | `polygon()` 直接画相交后的白幕终态 |
| 黄点弧度无法复现 | 无调整柄 API | 36 段正弦采样固定相位 0.4 |
| THANKS 被波形切断 | 文字层级 | 文字后插置顶跨波形 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样点 | 37 | 点列长度 |
| THANKS 字号 | 76pt | run 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市夜景；波形改双波；THANKS 改 MERCI。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
