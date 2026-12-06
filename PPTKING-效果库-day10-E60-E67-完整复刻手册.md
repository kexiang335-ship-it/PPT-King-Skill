# PPTKING 效果库 day10 完整复刻手册（E60–E67）

生成日期：2026-12-06
来源：plan.json day10 批次（8 条教程），全部旁白由 AudioTranscribe 转录，逐帧抽帧比对。

## 教程旁白原文

# day10 教程旁白转录（AudioTranscribe 原话）

## 7629534450100466033｜镂空渐变文字！高级！
[0:0.000,0:23.850] 一张图片一段文字该怎么拍出高级感？图片拉大铺满页面，再插入一个矩形渐变填充左边光圈，透明度100，无线条，加入文字，按CTRL先选形状再选文字，标题合并，形状剪除，完成展示。

## 7584991506307009841｜PPT斜纹形状-高级运用！
[0:0.000,0:3.850] 好看的图片是真好看，就是用起来少一半。
[0:3.950,0:33.650] 复制一张旁边备用。插入斜纹形状旋转垂直翻转，再来个水平翻转。拉到右侧，按住CTRL, 同时选中图片和形状合并，形状相交，选中备用。把它的饱和度调整为0，透明度80。右键剪切图片或纹理，填充剪贴板，抠出人物重叠，最后加入文案展示。

## 7579487435438024378｜PPT效果百搭的层次感效果！
[0:0.000,0:3.000] 青春没有售价，矩形创造神话。
[0:3.400,0:29.850] 再插入曲线，曲线随意走，闭合曲线，按住CTRL加，选上矩形合并形状相交实线白色透明度90，再加个左阴影，模糊20，距离5磅。同时按住CTRL加shift水平复制两个形状。颜色一调整，层次感就出现。
[0:31.200,0:44.700] 加入图片和文案，图片置于底层，再给它一次出手的机会，它会给图片添加一个放大动画，与上一动画同时持续时间6秒展示。

## 7585920263545752881｜PPT屎上雕花之波形！
[0:0.000,0:37.100] PPT史上雕花教程来了，画个矩形，再插入一个波形，旋转拉大，拖动黄点调整弧度，同时选中矩形和波形合并形状相交，加入文字，再选中波形和文字合并形状组合做镂空效果，填充白色透明度时无线条插入图片置于底层。如果再给他一次出手的机会，他会给图片添加放大动画，与上一动画同时持续8秒展示。

## 7592786500661202405｜PPT轮播动画，高级简单！
[0:0.000,0:3.850] 不是剪辑用不起，而是PPT更有性价比。
[0:3.900,0:38.500] 画个矩形，再插入一个椭圆，按住CTRL同时选中它们合并形状相交填充黑色无线条，再加个阴影颜色白色，透明度40，模糊20。复制一个旋转垂直翻转，底部对齐，给背景也填充黑色。插入图片，右键置于底层，粘贴文案，复制这一页图片，向前挪动更改文案，最后加入镶金边的平滑展示。

## 7691880934442015737｜PPT高级的撕纸创意排版
[0:0.000,0:23.700] 一张图片一段文字该怎么拍出高级感？去花瓣网挑选一个喜欢的撕纸素材，复制图片把它粘贴到PPT里，再插入任意多边形，沿着撕纸边缘绘制，回到起点闭合路径，填充白色无线条，最后插入文字，搞定。

## 7611338186643764401｜PPT目录页万能目录页公式
[0:0.000,0:31.800] PPT目录页该怎么美化？画个矩形，按CTRL水平复制多个，再画个椭圆，复制一个到下半。全选形状合并形状拆分，选中多余部分，按delete键把它们删除，依次给每个形状填充喜欢的颜色。全选形状无轮廓，背景有点空，加个渐变，最后再加入文案展示。

## 7658103165279277041｜毛玻璃滑动效果
[0:0.000,0:32.600] 零帧起手，图片我有复制在艺术效果里选择模糊半径50，插入平行四边形，按CTRL先选图片再选形状，合并形状相交，再添加一个阴影增加层次。加入文案，复制这页回第一页，把文字移出画板，点击形状右键裁剪，拖动两侧滑杆把它们移出画板，拉大图片效果更佳。
[0:32.700,0:36.150] 最后给第二页添加平滑切换，搞定。

---

# E60 · 镂空渐变文字

> 教程还原：@猫创PPT · https://www.douyin.com/video/7629534450100466033 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
满版睡莲照片；左侧白色渐变遮罩；右上图片填充镂空大标题；右下小字说明。命中3条即判定。

## 二、适用场景
适合：镂空渐变文字类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片拉大铺满页面 | `pic_cover()` 睡莲图满版 |
| 2 | 插入一个矩形渐变填充左边光圈，透明度100，无线条 | `gradient()` 左白不透明→右白全透明，`line.fill.background()` |
| 3 | 加入文字 | 右上深绿「春日」+ 英文 Spring + 右下说明 |
| 4 | 按CTRL先选形状再选文字，标题合并，形状剪除 | `text_picture_fill()` 把睡莲图填进「春日」字形，等价剪除透出底层 |
| 5 | 完成展示 | 导出终态 PNG 并与教程帧比对 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并后剪除不可直接写 | python-pptx 无布尔 API | `text_picture_fill()` 把图填进字形，视觉等价镂空 |
| 渐变光圈顺序错会丢填充 | a:gradFill 位置非法 | stop 用 0–100000，gf 插在 a:ln 前 |
| 文字被浅色遮罩冲淡 | 遮罩覆盖标题 | 标题后插、置顶 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变 stop | 2 | XML 回读 |
| 图片填充文字 | 1 | a:blipFill in rPr |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换樱花粉/秋叶黄；标题换季节名；说明改竖排。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。


---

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


---

# E62 · 波形层次感

> 教程还原：@猫创PPT · https://www.douyin.com/video/7579487435438024378 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
左侧山景被波形边界裁切；右侧半透明白幕与双层描边；绿色 My Holiday 标题；白色背景层次感。命中3条即判定。

## 二、适用场景
适合：波形层次感类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 青春没有售价，矩形创造神话 | 白底 + 满幅矩形概念 |
| 2 | 插入曲线，曲线随意走，闭合曲线，按住CTRL加选上矩形合并形状相交 | `wave_clip_points()` 采样闭合曲线 → `polygon()` 画波形照片裁片 |
| 3 | 实线白色透明度90，再加个左阴影，模糊20，距离5磅 | 白幕 `alpha=10` + `shadow()` 左阴影 |
| 4 | 同时按住CTRL加shift水平复制两个形状，颜色一调整，层次感就出现 | 波形边界叠三层（深绿/浅绿/白），层间偏移6px |
| 5 | 加入图片和文案，图片置于底层 | 青山图置底，右侧绿色「My Holiday」+ 英文说明 |
| 6 | 给图片添加放大动画，与上一动画同时持续时间6秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 曲线闭合相交不可写 | python-pptx 无布尔 API | `wave_clip_points()` 采样闭合曲线直接画相交终态 |
| 阴影方向相反 | direction 单位搞错 | 左阴影用 16200000（270°） |
| 白幕过实盖住照片 | alpha 参数写反 | alpha=10 表示 10% 不透明 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样点 | 37 | 点列长度 |
| 阴影 | 20/5 | blurRad/dist 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换雪山/海边；波形改双S；标题换金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。


---

# E63 · 波形镂空结尾

> 教程还原：@猫创PPT · https://www.douyin.com/video/7585920263545752881 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
绿色山野满版背景；中央 S 形波形白幕；大号斜体 THANKS 跨波形；右上 2025 小字。命中3条即判定。

## 二、适用场景
适合：波形镂空结尾类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，再插入一个波形，旋转拉大，拖动黄点调整弧度 | `wave_clip_points()` 生成放大后的 S 形波形边界 |
| 2 | 同时选中矩形和波形合并形状相交 | `polygon()` 直接画相交后的绿色波形照片裁片 |
| 3 | 加入文字，再选中波形和文字合并形状组合做镂空效果，填充白色透明度时无线条 | 右侧白幕 + 大号斜体 THANKS 跨波形镂空 |
| 4 | 插入图片置于底层 | 绿色山野图置底 |
| 5 | 放大动画与上一动画同时持续8秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 波形相交不可写 | python-pptx 无布尔 API | `polygon()` 直接画相交后的白幕终态 |
| 黄点弧度无法复现 | 无调整柄 API | 36 段正弦采样固定相位 0.4 |
| THANKS 被波形切断 | 文字层级 | 文字后插置顶跨波形 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样点 | 37 | 点列长度 |
| THANKS 字号 | 76pt | run 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市夜景；波形改双波；THANKS 改 MERCI。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。


---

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


---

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


---

# E66 · 万能目录页公式

> 教程还原：@猫创PPT · https://www.douyin.com/video/7611338186643764401 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
青绿渐变背景+半透明 CONTENTS；五块弧形彩色面板；01–05 编号；白/深色栏目名。命中3条即判定。

## 二、适用场景
适合：万能目录页公式类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，按CTRL水平复制多个 | 五个等宽原生矩形/曲边面板 |
| 2 | 再画个椭圆，复制一个到下半 | 上下椭圆与矩形叠加 |
| 3 | 全选形状合并形状拆分，选中多余部分按delete键删除 | `polygon()` 直接画拆分后的弧形五连屏（等价终态） |
| 4 | 依次给每个形状填充喜欢的颜色；全选形状无轮廓 | 橙/白/薄荷/米/青五色，无线条 |
| 5 | 背景有点空，加个渐变 | `gradient(angle=90)` 青色渐变背景 |
| 6 | 最后再加入文案展示 | 半透明 CONTENTS + 01–05 编号与栏目名 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并拆分不可写 | python-pptx 无布尔 API | `polygon()` 直接画拆分后的弧形五连屏 |
| 大标题过实压住面板 | 白字不透明 | `a:alpha=18%` 写进 run 的 solidFill |
| 面板边缘生硬 | 直角矩形 | 顶/底边按正弦曲线取 18px 弧度 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 弧形面板 | 5 | custGeom 数 |
| 面板颜色 | 5 种 | 回读 fill |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换蓝/紫渐变；面板改六宫格；编号改罗马数字。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。


---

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


---
