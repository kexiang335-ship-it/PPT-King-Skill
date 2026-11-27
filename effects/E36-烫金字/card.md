# E36 · 烫金字

> 教程还原：@猫创PPT · https://www.douyin.com/video/7632513892903824292 · 旁白：无旁白，步骤为推断。

## 一、一眼识别
深灰/黑底；大号中文文字；金色渐变图片填充；烫金质感。命中3条即判定。

## 二、适用场景
适合：烫金字类封面/结尾/目录；不适合：需要真实 3D 透视或大体量数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 粘贴金色渐变图片到要放字的位置 | 生成 GOLD 渐变图 |
| 2 | 选中文本，设置文本填充为图片 | `text_picture_fill(GOLD)` |
| 3 | 图片位置调好铺满文字 | blipFill stretch fillRect |
| 4 | 另取文字放大编辑，不能二次编辑 | 两层文字叠加高光 |
| 5 | 黑底突出金字 | 深灰底 |

## 四、坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 金字变白块 | blipFill 顺序错 | 插在 a:latin 之前 |
| 金色不均 | 渐变 stops 少 | 6 段金箔 stops |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 金色字号 | >50pt | rPr@sz |
| 图片填充 | 1处 | blipFill |
| 页数 | 1 | PNG 数 |

## 六、变体方向
换金为银/铜、换字、加立体阴影。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day2_builders.py`）。
