# E44 · 三角镂空封面

> 教程还原：@猫创PPT · https://www.douyin.com/video/7590739322238154993 · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
左侧白色五边形负形；夜空雪山湖面；两条白色斜线；英文大标题+日期。命中3条即判定。

## 二、适用场景
适合：三角镂空封面类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 三角形直接拿下，复制一个旋转，再复制一个继续旋转，压扁它，拉大对齐 | 三角形经旋转/压扁后得到白色左负形与交叉白线的几何骨架 |
| 2 | 画个矩形，按住CTRL先选矩形再选三角形，合并形状剪除，填充白色无线条 | `polygon()` 直接画剪除后的白色多边形（custGeom），无贴片 |
| 3 | 插入图片，移动右侧置于底层 | 星空湖照置于白色负形之下 |
| 4 | 粘贴文案 | 左侧 `Starry Night` + 说明 + 日期 |
| 5 | 给图片添加直线动画靠左，与上一动画同时持续8秒 | 原生路径动画参数写入 `params.json/native_animation`；终态取成品帧 |

## 四、问题解决 / 坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 白负形边缘不齐 | 三角形旋转后坐标浮点误差 | 直接给出最终 custGeom 顶点，避免多次旋转 |
| 参考帧有PPT界面 | 抽帧中点录制了编辑区 | 选 f_020 成品帧作 ref_final |
| 素材带鼠标光标 | 编辑态截图 | 裁图后按同高度像素复制补掉光标 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 白色多边形顶点 | 5 | custGeom 回读 |
| 白斜线 | 2 | connector 数 |
| 页数 | 1 | compare/p01.png |

## 六、变体方向
换夜景；白负形改左三角；斜线改单线。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。

### 动效落地说明（2026-11-28）
本卡的直线路径 / 放大缩小 / 飞入 / 平滑切换参数均写入 `params.json` 的 `native_animation` 与 `transition` 字段；
当前环境的 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法把对象动画写进 PPTX，
因此成品 PPTX 保存的是**教程终态静态帧**，平滑切换（p159:morph）在 E43/E47 已写入并可回读 entry=3954。
