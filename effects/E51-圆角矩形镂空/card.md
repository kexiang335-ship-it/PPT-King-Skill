# E51 · 圆角矩形镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7578688393078050937 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
四个错落胶囊内嵌布达拉宫；左侧红色书法标题；米白纸底；胶囊错落排列。命中3条即判定。

## 二、适用场景
适合：圆角矩形镂空类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入圆角矩形，拖动黄点圆角拉最大，按CTRL拖动复制3个 | 四个 `ROUNDED_RECTANGLE` 调 adjustment=0.5 成胶囊状 |
| 2 | 把它们错落排列 | 右侧四个胶囊错落高度排列 |
| 3 | 插入一个矩形，先选矩形再选圆角矩形合并形状剪除镂空，填充白色透明度10无线条 | 以白色底 + 四个 `shape_blip_fill()` 胶囊表达剪除镂空 |
| 4 | 插入图片置于底层，再加入文字 | 布达拉宫图置于胶囊底层，左侧红色书法「西藏印象」 |
| 5 | 给图片添加直线动画靠左，与上一动画同时持续8秒 | 原生路径动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 布尔剪除不可写 | python-pptx 无布尔 API | 胶囊形 ROUNDED_RECTANGLE + `shape_blip_fill()` 表达镂空 |
| 胶囊圆角不够 | adjustment 太小 | 设为 0.5 得到半圆端头 |
| 图片被文字盖 | 层级 | 胶囊先插、文字后插 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 胶囊数 | 4 | ROUNDED_RECTANGLE 数 |
| 圆角 adjustment | 0.5 | avLst 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市照片；胶囊改方形；标题改金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
