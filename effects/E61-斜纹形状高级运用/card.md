# E61 · 斜纹形状高级运用

> 教程还原：@猫创PPT · https://www.douyin.com/video/7584991506307009841 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
斜切平行四边形人像；灰度残影层；左侧米白纸面+红色书法标题；两枚红色标签。命中3条即判定。

## 二、适用场景
适合：斜纹形状高级运用类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 复制一张旁边备用 | 匠人照复制一份备用 |
| 2 | 插入斜纹形状旋转垂直翻转，再来个水平翻转，拉到右侧 | `a:custGeom` 平行四边形模拟斜纹形状 |
| 3 | 按住CTRL同时选中图片和形状合并，形状相交 | `polygon()` 直接画相交后的斜切区域并 `shape_blip_fill()` 填图 |
| 4 | 选中备用，饱和度调整为0，透明度80 | 备用图去饱和 + `pic_alpha(20)` 做灰度残影 |
| 5 | 右键剪切图片或纹理，填充剪贴板，抠出人物重叠 | `shape_blip_fill()` 把清晰人像填入斜切形状，形成重叠 |
| 6 | 最后加入文案展示 | 左上红色书法「匠心筑梦」+ 红色标签 + 说明 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 斜纹相交不可写 | python-pptx 无布尔 API | `a:custGeom` 平行四边形直接代表相交终态 |
| 灰度残影过实 | 图片填充不支持 alpha | `a:alphaModFix` 写进 a:blip |
| 素材有黄色光标 | 教程帧自带鼠标 | 裁切后用同背景像素块覆盖 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 平行四边形 | 2 | custGeom 数 |
| 灰度层 alpha | 20% | alphaModFix 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换任意人物照；斜纹角度改35°；标签改烫金。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
