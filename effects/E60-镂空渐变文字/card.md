# E60 · 镂空渐变文字

> 教程还原：@猫创PPT · https://www.douyin.com/video/7629534450100466033 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
满版睡莲照片；左侧白色渐变遮罩；右上图片填充镂空大标题；右下小字说明。命中3条即判定。

## 二、适用场景
适合：镂空渐变文字类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片拉大铺满页面 | `pic_cover()` 睡莲图满版 |
| 2 | 插入一个矩形渐变填充左边光圈，透明度100，无线条 | `gradient()` 左白不透明→右白全透明，`line.fill.background()` |
| 3 | 加入文字 | 右上深绿「春日」+ 英文 Spring + 右下说明 |
| 4 | 按CTRL先选形状再选文字，标题合并，形状剪除 | `text_picture_fill()` 把睡莲图填进「春日」字形，等价剪除透出底层 |
| 5 | 完成展示 | 导出终态 PNG 并与教程帧比对 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并后剪除不可直接写 | python-pptx 无布尔 API | `text_picture_fill()` 把图填进字形，视觉等价镂空 |
| 渐变光圈顺序错会丢填充 | a:gradFill 位置非法 | stop 用 0–100000，gf 插在 a:ln 前 |
| 文字被浅色遮罩冲淡 | 遮罩覆盖标题 | 标题后插、置顶 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变 stop | 2 | XML 回读 |
| 图片填充文字 | 1 | a:blipFill in rPr |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换樱花粉/秋叶黄；标题换季节名；说明改竖排。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
