# E41 · V型形状排版

> 教程还原：@猫创PPT · https://www.douyin.com/video/7589472145416300794 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
V形右向白边；彩色人物嵌在V形内；左侧灰度残影；棕色书法中文标题。命中3条即判定。

## 二、适用场景
适合：V型形状排版类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物就长胖，V型形状来救场 | 用 `pic_cover` 满版放木工照片 |
| 2 | 先选图片再选形状，合并形状相交放入原图 | `polygon()` 画右向 V 形 `a:custGeom`，再 `shape_blip_fill()` 把原图填进 V 形 |
| 3 | 在图片格式里饱和度调整为0，透明度80 | 底层副本 `a:satMod=0` + `pic_alpha(20)` 得到灰度残影 |
| 4 | 右键剪切图片或纹理填充剪贴板抠出人物重叠 | 形状图片填充 = 剪贴板填充的原生等价实现 |
| 5 | 最后加入文案展示 | 左上棕色书法标题 + 两行说明 + 两枚橙色按钮 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| V形填充把人压扁 | `stretch` 按形状包围盒拉伸 | 先按画幅裁一张干净源图，再 `shape_blip_fill()` |
| 灰度层盖住彩色人物 | 图层顺序反了 | 灰度层先插、V形后插 |
| 残留PPT编辑UI | 从教程帧裁图时坐标过大 | 只裁画布内部，避开左侧加号与底部字幕 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| V形顶点 | x≈960,y≈270 | `a:custGeom` 点列回读 |
| 灰度层透明度 | 80%（alpha=20） | `a:alphaModFix@amt=20000` |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换照片；V形改左向；按钮改金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
