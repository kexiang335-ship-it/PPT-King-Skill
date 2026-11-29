# E53 · 矩形剪除渐变遮罩

> 教程还原：@猫创PPT · https://www.douyin.com/video/7694135501007494009 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
罗马角斗场满版图；下半渐变白条；深色中文标题；文字清晰可读。命中3条即判定。

## 二、适用场景
适合：矩形剪除渐变遮罩类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画面太满，插入矩形盖住下半文字置于顶层 | 罗马角斗场图满版，下半置矩形 |
| 2 | 按CTRL先选矩形再选标题，合并形状剪除 | 以渐变白条承载标题（剪除关系的原生表达） |
| 3 | 渐变填充，左侧光标透明度100，右侧光标向左拉，文字更清晰无线条 | `gradient()` 白→透明，angle=0 |
| 4 | 选中下半元素右键组合，添加浮入动画与上一动画同时 | 原生浮入动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变方向反 | stop 顺序 | angle=0 左透明右不透 |
| 文字压在图上不清 | 渐变未覆盖文字区 | 白条先插、文字后插 |
| 组合后浮入丢失 | COM 组合不稳定 | 静态终态 + params 记录 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变stop | 3 | a:gs 数 |
| 白条高度 | 240px | rect 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换建筑图；渐变改竖向；标题改白色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
