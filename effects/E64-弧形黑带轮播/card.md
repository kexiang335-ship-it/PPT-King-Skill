# E64 · 弧形黑带轮播

> 教程还原：@猫创PPT · https://www.douyin.com/video/7592786500661202405 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
上下对称弧形黑带+金色描边；中央大图与两侧小图；金色居中标题；黑底两页平滑轮播。命中3条即判定。

## 二、适用场景
适合：弧形黑带轮播类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，再插入一个椭圆，按住CTRL同时选中它们合并形状相交 | `custGeom` 画上下两条弧形黑带（矩形∩椭圆等价） |
| 2 | 填充黑色无线条，再加阴影颜色白色透明度40，模糊20 | 黑带 + `shadow()` 白色外发光近似 |
| 3 | 复制一个旋转垂直翻转，底部对齐；背景也填充黑色 | 上下对称黑带 + 黑底 |
| 4 | 插入图片右键置于底层，粘贴文案 | 中央狮子/鹿图片 + 两侧小图置底，金色标题 |
| 5 | 复制这一页，图片向前挪动更改文案，最后加入镶金边的平滑展示 | 第二页换鹿图，`morph(prs,1400)` 写 p159:morph |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 矩形∩椭圆布尔不可写 | python-pptx 无布尔 API | `polygon()` 36 段采样画弧形黑带终态 |
| 白色阴影不明显 | 黑底上阴影同色 | shadow 颜色改白系并 alpha=40 |
| 第二页换图生硬 | 新建页无转场 | `morph(prs,1400)` 写 p159:morph |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 黑带 | 2/页 | custGeom 数 |
| morph | 1400ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换任意动物/活动照片；金边改银边；标题改中文。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
