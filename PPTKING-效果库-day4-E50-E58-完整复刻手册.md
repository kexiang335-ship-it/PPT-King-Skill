# PPT效果库 · day4 完整复刻手册（E50–E58）
> 日期：2026-11-29 · 来源：@猫创PPT 抖音教程 9 条 · 全部原生 PPT 对象复刻（python-pptx / a:custGeom / a:gradFill / a:blipFill / p159:morph），无 AI 生图、无 SVG 编译、无整页贴图。
## 概览
| 编号 | 名称 | 视频ID | 页数 | 核心技法 |
|---|---|---|---|---|
| E50 | 立体三维旋转图 | 7658650805055286641 | 2 | 透视面+放大人像+morph |
| E51 | 圆角矩形镂空 | 7578688393078050937 | 1 | 四胶囊图片填充+直线路径 |
| E52 | 梯形镂空折面 | 7690070008336365817 | 1 | 梯形折面+阴影20磅 |
| E53 | 矩形剪除渐变遮罩 | 7694135501007494009 | 1 | 下半渐变白条+浮入 |
| E54 | 电影式镂空谢幕 | 7581370758023474097 | 2 | 山景透字+黑条移出+morph |
| E55 | 渐变蒙版补宽 | 7680747029841493925 | 1 | 左白渐变+放大缩小 |
| E56 | 表格窗格渐隐 | 7685254018155231217 | 1 | 7x7半透明格+固定随机透明度 |
| E57 | 波形相交镂空 | 7593959591173910705 | 1 | 波形custGeom白幕+放大缩小 |
| E58 | 唱片金句结尾 | 7633226911746388089 | 1 | 原生椭圆唱片+图片填充+书法金句 |

---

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


# E51 · 圆角矩形镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7578688393078050937 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
四个错落胶囊内嵌布达拉宫；左侧红色书法标题；米白纸底；胶囊错落排列。命中3条即判定。

## 二、适用场景
适合：圆角矩形镂空类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入圆角矩形，拖动黄点圆角拉最大，按CTRL拖动复制3个 | 四个 `ROUNDED_RECTANGLE` 调 adjustment=0.5 成胶囊状 |
| 2 | 把它们错落排列 | 右侧四个胶囊错落高度排列 |
| 3 | 插入一个矩形，先选矩形再选圆角矩形合并形状剪除镂空，填充白色透明度10无线条 | 以白色底 + 四个 `shape_blip_fill()` 胶囊表达剪除镂空 |
| 4 | 插入图片置于底层，再加入文字 | 布达拉宫图置于胶囊底层，左侧红色书法「西藏印象」 |
| 5 | 给图片添加直线动画靠左，与上一动画同时持续8秒 | 原生路径动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 布尔剪除不可写 | python-pptx 无布尔 API | 胶囊形 ROUNDED_RECTANGLE + `shape_blip_fill()` 表达镂空 |
| 胶囊圆角不够 | adjustment 太小 | 设为 0.5 得到半圆端头 |
| 图片被文字盖 | 层级 | 胶囊先插、文字后插 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 胶囊数 | 4 | ROUNDED_RECTANGLE 数 |
| 圆角 adjustment | 0.5 | avLst 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市照片；胶囊改方形；标题改金色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E52 · 梯形镂空折面

> 教程还原：@猫创PPT · https://www.douyin.com/video/7690070008336365817 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
右侧四折手风琴梯形图；左侧黑色大字奔赴旷野；阴影立体感；米白纸底。命中3条即判定。

## 二、适用场景
适合：梯形镂空折面类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 梯形旋转90度，复制多两个，选中右侧两个梯形排列对齐，水平翻转 | `a:custGeom` 画梯形折面（手风琴四折） |
| 2 | 画个大矩形，先选矩形再选梯形，合并形状剪除，填充白色透明度10无线条 | 白色折面 + `shape_blip_fill()` 填布达拉宫图表达剪除 |
| 3 | 再添加一个阴影模糊20磅 | `shadow(blur=20)` |
| 4 | 插入图片和文字，选中图片右键置于底层 | 图置底、左侧黑色大字「奔赴旷野」 |
| 5 | 添加动画放大缩小与上一动画同时持续9秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 梯形旋转后坐标乱 | 多次旋转浮点误差 | 直接给最终 custGeom 顶点 |
| 阴影丢失 | 默认无阴影 | `shadow(blur=20)` |
| 折面断裂 | 折面间隙 | 顶点共用同一坐标 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 折面数 | 4 | custGeom 数 |
| 阴影模糊 | 20pt | effectLst 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换城市图；折面改 3 折；标题改红色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E53 · 矩形剪除渐变遮罩

> 教程还原：@猫创PPT · https://www.douyin.com/video/7694135501007494009 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
罗马角斗场满版图；下半渐变白条；深色中文标题；文字清晰可读。命中3条即判定。

## 二、适用场景
适合：矩形剪除渐变遮罩类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画面太满，插入矩形盖住下半文字置于顶层 | 罗马角斗场图满版，下半置矩形 |
| 2 | 按CTRL先选矩形再选标题，合并形状剪除 | 以渐变白条承载标题（剪除关系的原生表达） |
| 3 | 渐变填充，左侧光标透明度100，右侧光标向左拉，文字更清晰无线条 | `gradient()` 白→透明，angle=0 |
| 4 | 选中下半元素右键组合，添加浮入动画与上一动画同时 | 原生浮入动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变方向反 | stop 顺序 | angle=0 左透明右不透 |
| 文字压在图上不清 | 渐变未覆盖文字区 | 白条先插、文字后插 |
| 组合后浮入丢失 | COM 组合不稳定 | 静态终态 + params 记录 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变stop | 3 | a:gs 数 |
| 白条高度 | 240px | rect 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换建筑图；渐变改竖向；标题改白色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E54 · 电影式镂空谢幕

> 教程还原：@猫创PPT · https://www.douyin.com/video/7581370758023474097 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
山景从THANKS字形透出；上下黑色电影条（第1页）；第二页山景满版；平滑切换。命中3条即判定。

## 二、适用场景
适合：电影式镂空谢幕类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个画布一半的矩形，CTRL复制一个，插入文本加大放中心 | 上下两条黑带 + 中央大号 THANKS |
| 2 | 复制一个分身备用；Shift先选矩形再选文字，合并形状剪除；分身拉回来也剪，得到镂空矩形 | `text_picture_fill()` 让山景从 THANKS 字形中透出（镂空等价） |
| 3 | 填充黑色无线条，插入图片置于底层 | 黑底 + 山景透字 |
| 4 | 复制这页，第一页矩形上下移出画板，图片拉大 | 第二页山景满版 |
| 5 | 加文字浮入动画、第二页平滑切换 | 中文标题 + `morph(prs,1200)` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 合并形状剪除不可写 | COM 布尔不稳定 | `text_picture_fill()` 让山景透出字形 |
| 第二页无转场 | entry=0 | `morph()` 写 p159:morph |
| 文字被山景盖 | 层级 | 文字后插、图片填充 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 透字页数 | 2 | th0/th1 |
| morph | 1200ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换山景；THANKS 改中文；黑条改金边。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E55 · 渐变蒙版补宽

> 教程还原：@猫创PPT · https://www.douyin.com/video/7680747029841493925 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
春景湖畔满版；左侧白色渐变遮罩；绿色书法标题；文字清晰。命中3条即判定。

## 二、适用场景
适合：渐变蒙版补宽类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入矩形渐变，填充角度改为0 | `gradient(angle=0)` 左→右 |
| 2 | 光圈全部填充白色，右侧透明度100，左侧光圈向右拉 | stops 左白不透→右白透明，遮图片左缘 |
| 3 | 遮盖图片边缘无线条 | `line.fill.background()` |
| 4 | 加入文案 | 绿色书法「风沐青芜」+ 说明 |
| 5 | 图片加放大缩小动画与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 渐变方向反 | stop 顺序错 | 左侧不透、右侧透明 |
| 图片拉伸变形 | 直接拉伸 | `pic_cover()` 等比裁切 |
| 渐变盖住文字 | 层级 | 渐变先插、文字后插 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 渐变角度 | 0° | a:lin@ang=0 |
| 渐变宽度 | 620px | rect 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换春景；渐变改右侧；标题改黑色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E56 · 表格窗格渐隐

> 教程还原：@猫创PPT · https://www.douyin.com/video/7685254018155231217 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
右侧花图被7×7半透明格覆盖；粉红大字FLOWER GIFTS；左侧英文说明；半隐半显窗格。命中3条即判定。

## 二、适用场景
适合：表格窗格渐隐类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入表格7行7列，拉大盖住图片 | 右侧 7×7 个原生矩形格覆盖花图 |
| 2 | 填充白色，透明度100 | 每格 `rect(fill=FFFFFF, alpha=...)` |
| 3 | 依次对每个格子透明度调整，跟着感觉随机调整，形成半隐半显 | 伪随机透明度序列（固定种子可复现） |
| 4 | 最后加入文案 | 左侧粉色「FLOWER GIFTS」+ 英文说明 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 真表格单元格透明度不可控 | python-pptx 限制 | 7×7 原生矩形格 + `alpha` |
| 透明度随机不可复现 | 未固定种子 | `Random(7)` 固定序列 |
| 花图分辨率低 | 竖屏帧裁切 | 小幅使用 + 窗格遮掩 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 窗格数 | 49 | cell 名数 |
| 透明度档 | 8 档 | alpha 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换照片；表格改 5×5；主色改蓝。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


# E57 · 波形相交镂空

> 教程还原：@猫创PPT · https://www.douyin.com/video/7593959591173910705 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
波形边界白色半透明幕；金色THANKS大字；花卉背景；2026 TRAVEL DIARY。命中3条即判定。

## 二、适用场景
适合：波形相交镂空类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 矩形只管拉大，再插入波形，把它旋转拉大，拖动黄点调整弧度 | `arc_band()` 24 段采样波形 + 矩形组合 |
| 2 | CTRL同时选矩形和波形合并形状相交 | `polygon()` 直接画相交后的波形边白幕（custGeom） |
| 3 | 插入文本，再次选中它们合并形状组合，填充白色透明度10 | 白幕半透明 + 黑/渐变 THANKS 文字 |
| 4 | 插入图片置于底层 | 花卉图置于底层 |
| 5 | 放大缩小动画与上一动画同时持续8秒，再加其他文案 | 原生缩放动画参数写入 `params.json/native_animation` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 波形相交不可写 | 无布尔 API | `wave_mask()` 折线 custGeom 直接画相交形 |
| 白色透明度过高看不见 | 10% 太淡 | alpha=88 保可见 |
| 花图带字幕 | 教程帧底部 | 只裁画布内花区 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 波形采样 | 24 段 | custGeom 点数 |
| 白幕透明度 | 88% | a:alpha 回读 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换背景图；波形改双波；标题改白色。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。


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

