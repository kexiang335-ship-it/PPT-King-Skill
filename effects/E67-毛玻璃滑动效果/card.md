# E67 · 毛玻璃滑动效果

> 教程还原：@猫创PPT · https://www.douyin.com/video/7658103165279277041 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
斜置平行四边形毛玻璃条；故宫/红墙照片底；竖排白色中文标题+红印章；两页平滑滑动切换。命中3条即判定。

## 二、适用场景
适合：毛玻璃滑动效果类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片复制，在艺术效果里选择模糊半径50 | 故宫照复制一份作为毛玻璃底层素材 |
| 2 | 插入平行四边形，按CTRL先选图片再选形状，合并形状相交 | `polygon()` 画平行四边形裁片 + `shape_blip_fill()` 填图 |
| 3 | 再添加一个阴影增加层次 | `shadow(blur=16, dist=5)` |
| 4 | 加入文案 | 竖排白字「雅韵东方 / 紫禁风华」+ 红印章 + 仙鹤 |
| 5 | 复制这页回第一页，把文字移出画板；裁剪滑杆移出画板，拉大图片 | 第二页换红色建筑特写，玻璃条移出画板 |
| 6 | 给第二页添加平滑切换 | `morph(prs,1400)` 写 p159:morph |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 艺术效果模糊不可写 | python-pptx 无艺术效果 API | 形状图片填充 + 白色半透明层近似毛玻璃 |
| 平行四边形相交不可写 | 无布尔 API | `polygon()` 直接画平行四边形裁片 |
| 裁切滑杆无法复现 | 无 Cropping API 语义 | 第二页玻璃条移出画板 + morph 表达滑动 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 平行四边形 | 1 | custGeom 数 |
| morph | 1400ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换城市夜景；玻璃条改斜角；文案换竖排金句。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
