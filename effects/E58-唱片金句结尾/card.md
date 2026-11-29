# E58 · 唱片金句结尾

> 教程还原：@猫创PPT · https://www.douyin.com/video/7633226911746388089 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
左侧黑胶唱片+唱针；中心日落图填充；右侧白色书法金句；深色海上日落背景。命中3条即判定。

## 二、适用场景
适合：唱片金句结尾类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入图片，艺术效果模糊半径50，剪切粘贴回去，玻璃效果亮度-40 | 海上日落图 + 暗化蒙版近似 |
| 2 | 插入唱片素材，再插入原图，画个圆环，CTRL先选图片再选圆环合并形状相交，白色宽度4磅 | `donut_sector()` 画唱片圆环 + `shape_blip_fill()` 中心填原图 |
| 3 | 调整大小挪到唱片中心，框选组合，加入唱针和文字 | 多个椭圆叠成唱片 + connector 唱针 |
| 4 | 文字移到画板上方，加入金句，画矩形渐变填充模拟渐隐，无线条，复制旋转垂直翻转 | `gradient()` 渐隐条 + 白色书法金句 |
| 5 | 唱片拖螺旋、文字飞入、金句淡化，全选与上一动画同时，第一个15秒重复到幻灯片末尾 | 原生动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 唱片素材不可生成 | 禁 AI 生图 | 同心椭圆 + `shape_blip_fill()` 中心填图 |
| 圆环相交不可写 | 无布尔 API | `ellipse` 叠层近似 |
| 渐隐条方向 | stop 位置 | 0–100000 写满 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 唱片同心圆 | 4 | ellipse 数 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换日落图；唱片改胶片；金句改白色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
