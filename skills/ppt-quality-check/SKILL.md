---
name: ppt-quality-check
description: 检查PPTX是否损坏、空白页、文字溢出、对象重叠、字体缺失、图片丢失、页面尺寸比例、文字内容、页面顺序、图片分辨率、元素是否可编辑，并渲染PDF做视觉核查，生成问题清单；含字体落地（中文字体是否真生效、字体名是否踩雷）与动效落地（转场是否写了、动画是否自动播）两项专项审计。使用当交付前需要质量把关、验证图片转PPT是否真的可编辑、检查导出PDF是否完整、客户反馈"字体不对/没有切换效果"时。触发词：质量检查、质检、检查PPT、验证可编辑、问题清单、字体检查、动效检查、转场没生效。
---

# PPT 质量检测技能

## 双重检查

1. **结构检查**（python-pptx + XML）：文件是否损坏/可打开、空白页、文字溢出估算、元素高度重叠、图片分辨率（<96 DPI 告警）、页面尺寸/比例、文字与形状统计、可编辑度评级。
2. **渲染检查**：LibreOffice（缺失则 PowerPoint COM）渲染为 PDF → PyMuPDF 检查页数与空白页，识别渲染异常。

## 输出

- `quality-report.json`（结构化）+ 控制台摘要。
- 问题分级：error / warn / info；可自动修复项标注并交对应技能（如溢出→复刻技能，缺图→还原技能），不可自动修复项交总控专家。

## 可编辑度判定

- high：无整页图片背景且存在原生文字对象。
- partial：含整页图片或缺少原生文字——提示复刻技能重做。

## 调用示例

```bash
PY="D:/Apps/python314/python.exe"
S="D:/PPT-Order-Studio/skills/ppt-quality-check/scripts/quality_check.py"
"$PY" "$S" output/final.pptx --out output/report
"$PY" "$S" output/final.pptx --out output/report --no-render
```

依赖：python-pptx、PyMuPDF、LibreOffice 或 pywin32。

---

## 字体与动效专项审计（2026-11-27 新增，交付前必跑）

结构与视觉都过关、客户却反馈「字体不是那副样子」「怎么没有切换效果」，是两类**XML 层静默失败**：字体只写了 `a:latin` 中文回落、新建页默认 `EntryEffect=0` 硬切。渲染成 PDF 看不出来（PDF 里字体已被替换、转场本来就不体现），必须在 XML 层查。

### 一条命令审完

```bash
PY="D:/Apps/python314/python.exe"
S="D:/PPT-Order-Studio/skills/ppt-quality-check/scripts/font_anim_audit.py"
"$PY" "$S" output/final.pptx                  # 打印摘要
"$PY" "$S" output/final.pptx --json output/font_anim.json   # 出结构化报告
```

退出码 0 = 通过，1 = 有 error。

### 它查什么

| 项 | 判定 | 级别 |
|---|---|---|
| 每个 run 的 `a:latin`/`a:ea`/`a:cs` | 全空 → 中文回落主题字体 | **error** |
| 字体名在高危名单 | `STSong`（华文宋体，非华文中宋）、`Source Han Serif SC Heavy`（换机掉字） | **error** |
| 字体名是占位/主题 | `+mn-ea` / `等线` / 空 | **error** |
| 每页是否有 `p:transition` | 没有 = 硬切 | **error** |
| 转场类型 | 应为 `p159:morph`（`Requires="p159"` 且命名空间是 **2015/09**） | warn |
| 动画触发 | `p:cond@delay="indefinite"` = 要点击才播 | warn |
| 缩放幅度 | `animScale@by` > 130% 过猛 | warn |
| 全稿字体族数 | 只有 1 族且 run 数 > 20 | warn（"没想过字体"信号） |

### 不合格怎么修

用同目录的 `fix_font_anim.py` 一次性补齐（字体三写 + Morph 1.2s + 背景 10s/118% 推近并改自动播）：

```bash
"$PY" "D:/PPT-Order-Studio/skills/ppt-quality-check/scripts/fix_font_anim.py"       in.pptx out.pptx --title-font "HarmonyOS Sans SC Bold" --body-font "HarmonyOS Sans SC"
```

修完再用 `font_anim_audit.py` 复核，最后用 COM 抽一页确认可打开且 `entry=3954 dur=1.2 anims>=1`。

> 字体名白名单与排版规则见 `library/docs/07-文字与字体.md`；动效写法见 `library/docs/05-动效与切换.md`。
