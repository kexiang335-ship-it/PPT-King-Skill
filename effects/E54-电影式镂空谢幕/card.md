# E54 · 电影式镂空谢幕

> 教程还原：@猫创PPT · https://www.douyin.com/video/7581370758023474097 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
山景从THANKS字形透出；上下黑色电影条（第1页）；第二页山景满版；平滑切换。命中3条即判定。

## 二、适用场景
适合：电影式镂空谢幕类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个画布一半的矩形，CTRL复制一个，插入文本加大放中心 | 上下两条黑带 + 中央大号 THANKS |
| 2 | 复制一个分身备用；Shift先选矩形再选文字，合并形状剪除；分身拉回来也剪，得到镂空矩形 | `text_picture_fill()` 让山景从 THANKS 字形中透出（镂空等价） |
| 3 | 填充黑色无线条，插入图片置于底层 | 黑底 + 山景透字 |
| 4 | 复制这页，第一页矩形上下移出画板，图片拉大 | 第二页山景满版 |
| 5 | 加文字浮入动画、第二页平滑切换 | 中文标题 + `morph(prs,1200)` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并形状剪除不可写 | COM 布尔不稳定 | `text_picture_fill()` 让山景透出字形 |
| 第二页无转场 | entry=0 | `morph()` 写 p159:morph |
| 文字被山景盖 | 层级 | 文字后插、图片填充 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 透字页数 | 2 | th0/th1 |
| morph | 1200ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换山景；THANKS 改中文；黑条改金边。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
