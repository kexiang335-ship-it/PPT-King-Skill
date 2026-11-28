# E42 · 三图弧形轮播

> 教程还原：@猫创PPT · https://www.douyin.com/video/7579072450232863353 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
三张风景并排；上下白色弧形带；绿色斜体英文标题；底部细线。命中3条即判定。

## 二、适用场景
适合：三图弧形轮播类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 全选图片，右键把它们组合，图片拉大效果更佳 | 三张风景裁切后并排铺满中部，视作一个组合 |
| 2 | 左侧画板对齐，给它添加一个直线动画靠左，与上一动画同时，持续10秒 | 原生路径动画参数写入 `params.json/native_animation`；静态帧取终态 |
| 3 | 拖动红点调整动画路径 | 路径终点为图片组左移一个画幅 |
| 4 | 画个椭圆，再画个矩形，同时选中它们合并形状相交，填充白色无线条 | `polygon()` 用 28 段折线近似椭圆∩矩形 → 上下白色弧形带 |
| 5 | 加个阴影，复制一个旋转，垂直翻转底部对齐 | `shadow()` + 底部弧带垂直翻转 |
| 6 | 最后加入文字展示 | 顶部绿色斜体 `My travel diary` + 底部说明 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 椭圆∩矩形无法直接 COM 布尔 | python-pptx 无布尔 API | 用 28 段折线 `a:custGeom` 近似弧带，视觉等价 |
| 白弧压住照片过多 | 弧高取值过大 | 上弧中心 202、下弧中心 328，保留 138px 图片带 |
| 图片比例失真 | `pic_cover` 按 298×138 裁切 | 先裁再放，不走 stretch |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 照片数 | 3 | shape name photo0..2 |
| 白色弧带 | 2 | custGeom 数 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换三张旅行照；弧带走波浪；标题换中文。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
