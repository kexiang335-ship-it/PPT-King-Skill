# E48 · 圆角矩形镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7628034780357738417 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
山湖照片满版；X形白色镂空框；左上角深棕衬线英文；半透明白幕。命中3条即判定。

## 二、适用场景
适合：圆角矩形镂空类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入圆角矩形，拖动黄点调整弧度旋转，按CTRL复制一个两个 | 三个圆角矩形旋转 45° / -45° 构成 X 骨架 |
| 2 | 再画个大矩形，先选矩形再选圆角矩形，合并形状剪除镂空它 | `polygon()` 直接生成镂空后的 X 形白框（custGeom） |
| 3 | 填充白色，透明度10，无线条，再给它添加一个阴影 | `polygon(alpha=10)` + `shadow()` |
| 4 | 加入图片和文字，图片置于底层做背景 | 山湖图满版置底，左侧半透明白幕+深棕衬线标题 |
| 5 | 添加放大缩小动画，与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| COM 布尔剪除不稳定 | 多次旋转+剪除会丢形状 | 用 custGeom 直接画剪除后的 X 形白框 |
| 白色透明度过低看不出 | 10% 在浅图上几乎不可见 | 叠加两条 42% 白斜带强化轮廓 |
| 英文标题字体回退 | 字体三写缺失 | 英文标题用 Times New Roman，中文说明用 text3 三写 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| X形斜带 | 2 | custGeom 数 |
| 白幕透明度 | 10% | a:alpha@val=10000 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换风景；X形改菱形；透明度调到20%。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
