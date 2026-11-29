# E52 · 梯形镂空折面

> 教程还原：@猫创PPT · https://www.douyin.com/video/7690070008336365817 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
右侧四折手风琴梯形图；左侧黑色大字奔赴旷野；阴影立体感；米白纸底。命中3条即判定。

## 二、适用场景
适合：梯形镂空折面类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 梯形旋转90度，复制多两个，选中右侧两个梯形排列对齐，水平翻转 | `a:custGeom` 画梯形折面（手风琴四折） |
| 2 | 画个大矩形，先选矩形再选梯形，合并形状剪除，填充白色透明度10无线条 | 白色折面 + `shape_blip_fill()` 填布达拉宫图表达剪除 |
| 3 | 再添加一个阴影模糊20磅 | `shadow(blur=20)` |
| 4 | 插入图片和文字，选中图片右键置于底层 | 图置底、左侧黑色大字「奔赴旷野」 |
| 5 | 添加动画放大缩小与上一动画同时持续9秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 梯形旋转后坐标乱 | 多次旋转浮点误差 | 直接给最终 custGeom 顶点 |
| 阴影丢失 | 默认无阴影 | `shadow(blur=20)` |
| 折面断裂 | 折面间隙 | 顶点共用同一坐标 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 折面数 | 4 | custGeom 数 |
| 阴影模糊 | 20pt | effectLst 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市图；折面改 3 折；标题改红色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
