# E65 · 撕纸创意排版

> 教程还原：@猫创PPT · https://www.douyin.com/video/7691880934442015737 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
右侧汉服人物照片；左侧白色撕纸锯齿边缘；红色书法大标题+印章；米白正文竖列。命中3条即判定。

## 二、适用场景
适合：撕纸创意排版类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 去花瓣网挑选一个喜欢的撕纸素材 | 使用库内已有撕纸纹理作为形态参考（不贴整页） |
| 2 | 复制图片把它粘贴到PPT里 | 汉服女子照片置于右半页 |
| 3 | 插入任意多边形，沿着撕纸边缘绘制，回到起点闭合路径 | `build_freeform()` 沿锯齿边缘画 30 段闭合自由多边形 |
| 4 | 填充白色无线条 | 撕纸白幕填充白色、`line.fill.background()` |
| 5 | 最后插入文字 | 左上红色书法「何为汉服」+ 印章 + 竖排说明 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 撕纸素材不可生成 | 禁 AI 生图/禁整页贴图 | `build_freeform()` 30 段锯齿边缘画原生白幕 |
| 素材有水印风险 | 花瓣网原图带选中框 | 只裁人物照片区域，撕纸形态用矢量重建 |
| 文字压到照片 | 层级 | 白幕先插、文字后插 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 撕纸采样点 | 32 | 点列长度 |
| 标题字号 | 62pt | run 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换任意人像；撕纸边缘改圆润/更碎；标题改竖排。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
