# E45 · 红色渐变遮罩

> 教程还原：@猫创PPT · https://www.douyin.com/video/7660323389957177009 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
舞狮照片；左侧红色到透明渐变；白色书法中文大字；金色印章。命中3条即判定。

## 二、适用场景
适合：红色渐变遮罩类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物不好看 | 舞狮照满版裁切 |
| 2 | 画个大矩形，渐变填充颜色改为红色，右侧光标透明度拉满，左侧光标向右拉 | `gradient()` 红→透明，角度 0°（左到右） |
| 3 | 遮住图片边缘无线条 | 矩形 `line.fill.background()`，覆盖图片左侧 |
| 4 | 加入文案 | 白色书法 `英歌舞` + 说明 + 印章块 |
| 5 | 给图片添加放大缩小动画，与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变方向反了 | angle=0 的 stop 顺序按左→右 | 左stop不透明、右stop透明 |
| 渐变矩形有黑边 | 默认 line | `line.fill.background()` |
| 素材含字幕 | 教程帧底部有字幕 | 只裁画布内部 y<0.865 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变stop | 3 | a:gs 数 |
| 渐变角度 | 0° | a:lin@ang=0 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换主色；改竖向渐变；标题换白色书法。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
