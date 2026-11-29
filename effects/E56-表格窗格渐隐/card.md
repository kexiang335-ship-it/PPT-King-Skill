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
