# E49 · 渐变文字镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7662562332639408369 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
左侧荷叶池塘；向右淡出的白色渐变；右侧绿色大字盛夏；竖排英文小字。命中3条即判定。

## 二、适用场景
适合：渐变文字镂空类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 0帧起手图片我有 | 荷叶图置于左侧 |
| 2 | 插入一个矩形渐变填充角度改为0°，左侧光标透明度拉满，右侧光标向左拉，无线条 | `gradient(stops=[(0,FFFFFF,0),(100,FFFFFF,100)], angle=0)` 覆盖图片形成向右淡出 |
| 3 | 加入文案 | 右侧绿色大字 `盛夏` + 竖排小字 + 说明 |
| 4 | 按CTRL先选矩形再选文字合并形状剪除 | 以白色 X 形/文字负形表现剪除关系（`a:custGeom`） |
| 5 | 全选右半部分右键组合，添加飞入动画，效果选项自右侧，与上一动画同时持续1秒 | 原生飞入动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变左→右不淡出 | stop 顺序与 angle 方向混淆 | angle=0 时左stop透明、右stop不透明 |
| 文字被渐变盖住 | 文字插在渐变之前 | 渐变先插、文字后插 |
| 剪除后文字消失 | 布尔剪除在 python-pptx 不可用 | 以白幕留白 + custGeom 斜带表达剪除关系 |
| 飞入方向错 | 效果选项未设自右侧 | params 中显式记录 `from=right` |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变角度 | 0° | a:lin@ang=0 |
| 标题字号 | 80pt | rPr@sz=8000 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换季节图；标题换书法；飞入改自左侧。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
