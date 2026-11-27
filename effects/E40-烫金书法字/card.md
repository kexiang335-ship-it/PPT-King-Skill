# E40 · 烫金书法字

> 教程还原：@猫创PPT · https://www.douyin.com/video/7670467506616323195 · 旁白：无旁白，步骤为推断。

## 一、一眼识别
黑底；毛笔书法大字；金箔渐变填充；底部说明小字。命中3条即判定。

## 二、适用场景
适合：烫金书法字类封面/结尾/目录；不适合：需要真实 3D 透视或大体量数据图表的页面。

## 三、教程原始步骤与复刻过程
| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 选毛笔字体，敲出文案，字号拉大 | `font="STKaiti"` 96pt |
| 2 | 生成金色渐变图片（金箔） | PIL 生成 GOLD 渐变（非AI生图） |
| 3 | 图片填充文字 | `text_picture_fill(GOLD)` |
| 4 | 调整大小位置 | 居中对齐 |
| 5 | 黑底突出金箔质感 | 深色底 |

## 四、坑
| 现象 | 真因 | 解法 |
|---|---|---|
| 金箔纹理缺失 | 无现成素材 | PIL 6段渐变模拟 |
| 字填充失败 | blipFill 顺序 | 插在 a:latin 前 |

## 五、自检指标（数值区间 + 测量方法）
| 指标 | 区间 | 测量 |
|---|---|---|
| 书法字号 | >90pt | rPr@sz |
| 金箔填充 | 1处 | blipFill |
| 页数 | 1 | PNG 数 |

## 六、变体方向
换字、金箔改银箔、加投影。

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p01.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day2_builders.py`）。
