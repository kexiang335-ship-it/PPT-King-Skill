# E66 · 万能目录页公式

> 教程还原：@猫创PPT · https://www.douyin.com/video/7611338186643764401 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
青绿渐变背景+半透明 CONTENTS；五块弧形彩色面板；01–05 编号；白/深色栏目名。命中3条即判定。

## 二、适用场景
适合：万能目录页公式类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，按CTRL水平复制多个 | 五个等宽原生矩形/曲边面板 |
| 2 | 再画个椭圆，复制一个到下半 | 上下椭圆与矩形叠加 |
| 3 | 全选形状合并形状拆分，选中多余部分按delete键删除 | `polygon()` 直接画拆分后的弧形五连屏（等价终态） |
| 4 | 依次给每个形状填充喜欢的颜色；全选形状无轮廓 | 橙/白/薄荷/米/青五色，无线条 |
| 5 | 背景有点空，加个渐变 | `gradient(angle=90)` 青色渐变背景 |
| 6 | 最后再加入文案展示 | 半透明 CONTENTS + 01–05 编号与栏目名 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并拆分不可写 | python-pptx 无布尔 API | `polygon()` 直接画拆分后的弧形五连屏 |
| 大标题过实压住面板 | 白字不透明 | `a:alpha=18%` 写进 run 的 solidFill |
| 面板边缘生硬 | 直角矩形 | 顶/底边按正弦曲线取 18px 弧度 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 弧形面板 | 5 | custGeom 数 |
| 面板颜色 | 5 种 | 回读 fill |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换蓝/紫渐变；面板改六宫格；编号改罗马数字。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
