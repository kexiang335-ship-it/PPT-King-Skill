# E47 · 黑白条电影开场

> 教程还原：@猫创PPT · https://www.douyin.com/video/7680013689794125754 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
晨雾山景满版；上下黑色电影条；白色书法中文标题；平滑切换黑条移出。命中3条即判定。

## 二、适用场景
适合：黑白条电影开场类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 矩形就在眼下填充改为黑色无线条 | 上下两条黑色矩形 `rect(fill=000000)` |
| 2 | 按住CTRL复制一个到下半 | 复制下黑条 |
| 3 | 插入图片把它拉大，右键置于底层做背景 | 晨雾山景满版置于底层 |
| 4 | 复制这一页恢复图片大小，矩形上下移出画板 | 第二页黑条移出画板 |
| 5 | 再加入标题 | 白色书法 `新时代的追梦人` |
| 6 | 给第二页添加切换平滑 | `morph(prs, 1000)` |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 黑条不够黑 | 主题色影响 | 显式 `fill=000000` + 无线条 |
| 第二页无转场 | 新建页默认 entry=0 | `morph()` 写 p159:morph |
| 书法字中文回退 | 只写 a:latin | `text3()` 三写 a:latin/a:ea/a:cs |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 黑条 | 2（仅第1页） | rect 回读 |
| 切换 | p159:morph 1000ms | sld 回读 |
| 页数 | 2 | compare/p01,p02 |

## 六、变体方向
换山景；黑条改金边；标题改横排英文。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p02.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
