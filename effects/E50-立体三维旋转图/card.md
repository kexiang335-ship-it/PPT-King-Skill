# E50 · 立体三维旋转图

> 教程还原：@猫创PPT · https://www.douyin.com/video/7658650805055286641 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
麦田老人清晰人像；三维倾斜透视截图面；白色书法标题+绿色按钮；两页平滑切换。命中3条即判定。

## 二、适用场景
适合：立体三维旋转图类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入图片，艺术效果里选择模糊半径50，再调整图片亮度-40 | `pic_cover()` 放麦田老人，`a:blip/a:blur` 近似模糊 + 暗化蒙版 |
| 2 | 插入原图，给他来个全屏截图，截图插入到PPT里，原图删掉 | 以 `pic_cover()` 满幅原图代表全屏截图 |
| 3 | 抠出人物把它重叠 | 用同一张清晰原图覆盖在模糊层之上（重叠人像） |
| 4 | 给截图添加三维旋转角度适度宽松，Y旋转调为0 | `a:custGeom` 画梯形透视面 + `shape_blip_fill()` 填图，表示三维倾斜 |
| 5 | 复制这一页，Y旋转290°，拉到底部对齐放大人物 | 第二页透视面反向倾斜 + 人像放大，两页交替 |
| 6 | 再加入文案，最后添加平滑切换 | 白书法标题+绿按钮，`morph(prs,1400)` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 三维旋转无法直接写 | python-pptx 无 3D API | `a:custGeom` 梯形透视面 + 图片填充近似 |
| 人物不突出 | 模糊层盖住人物 | 清晰人像覆盖 + 放大 |
| 换页生硬 | 新建页无转场 | `morph()` 写 p159:morph |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 透视面 | 2（两页各1） | custGeom 数 |
| morph | 1400ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换风景人像；透视面改倾斜角；按钮改金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
