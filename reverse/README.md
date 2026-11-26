# 反推协议 v1.0

> 客户发来一份模板（.pptx / .pdf / 截图），目标是回答三个问题：
> **① 它是什么效果？② 我库里有没有？③ 有的话我该怎么改？**

---

## 第 0 步 · 先判件型（决定反推精度上限）

| 件型 | 能读到什么 | 反推精度 | 走哪条路 |
|---|---|---|---|
| `.pptx` | 形状树、全部参数、动画、切换、母版 | **高**（可精确到小数点） | 全流程 A |
| `.pdf` | 只能导出页面图 + OCR 文字坐标 | **中**（只能判结构，判不了参数） | 流程 B |
| 截图 / 短视频 | 只有像素 | **低**（只能判视觉指纹） | 流程 C |

必须在一开始就告诉客户当前件型能达到的精度。**不要把"看图猜"说成"还原"**——这是这个库最容易被砸口碑的地方。

---

## 流程 A · `.pptx` 全套反推（六步）

### A1 · 收件固化（不改原件）

```bash
cp "<客户文件>" "D:/PPT-Order-Studio/input/raw/<日期>_<客户名>_原件.pptx"
```

原文件永不覆盖、永不上传第三方。这是铁律。

### A2 · 逐页导出 PNG

用 PowerPoint COM 导出 1600×900（**不是** WPS，也不是截图工具），存到 `library/reverse/<case>/pages/`。

```
导出前先杀残留 POWERPNT 进程；COM 报 CO_E_SERVER_EXEC_FAILURE 时重试 4 次，每次重试前先杀进程。
中文路径在 PowerShell 5.1 下会失败 → 先 cp 到 D:/temp/<case>/ 再导。
```

### A3 · 读对象树（最关键的一步）

用 python-pptx 逐页 dump，输出结构化清单：

```python
for page_index, slide in enumerate(prs.slides):
    for sh in slide.shapes:
        # 必读：shape_type / name / left / top / width / height / rotation
        # 必读：fill.type / fill.fore_color.rgb / 透明度（读 XML a:alpha）
        # 必读：line.width / line.color
        # 必读：shadow（读 XML a:effectLst/a:outerShdw 的 blurRad/dist/dir/algn）
        # 必读：adjustments（圆环内径、圆角半径等）
        # 必读：是否组合（shape_type == 6）及组内子对象
        # 必读：a:xfrm@rot 的原始值（不要用 sh.rotation，它会归一化）
    # 必读：切换效果（读 mc:AlternateContent 里有没有 p159:morph）
    # 必读：动画（读 p:timing/p:seq）
```

**三个必查项，漏一个就会误判：**

| 必查 | 为什么 |
|---|---|
| `a:xfrm@rot` 原始值 | `sh.rotation` 会把 360° 读成 0°，看起来"没旋转"，实际是转了一整圈 |
| `mc:AlternateContent` | Morph 藏在里面，不查会误判成"没有切换效果" |
| 组合内部子对象的旋转 | 组内文字若各自旋转，说明是"径向文字"；若全为 0，说明是普通横排 |

### A4 · 抽特征指纹

按 `_template/card.schema.md` 第三节的九个字段填一份 `fingerprint_query.json`。

判定 `motion_driver` 的方法（这是区分度的核心）：

| 观察 | 判定 |
|---|---|
| 存在组合对象，且相邻页该组的 `rot` 差值为 90 的倍数 | `group_rotation_increment` |
| 无组合，但同位置元素在相邻页换了坐标 | `coordinate_shift` |
| 每页元素有独立的 `p:timing` 入场序列 | `per_element_entrance` |
| 有路径动画 `p:animMotion` | `path_follow` |

### A5 · 打分匹配

对 `INDEX.json` 里 `status == done` 的每张卡，读它的 `fingerprint.json`，按 `weight` 加权求和：

```
score = Σ ( weight[f] × match(query[f], card[f]) )

match：
  枚举型（primary_component / symmetry / dominant_effect / transition /
         text_orientation / background / motion_driver）
      → 完全相等得 1.0，同族得 0.5，否则 0
  数值型（component_count）
      → 1 - min(1, |q - c| / max(q, c, 1))
  布尔型（grouped）
      → 相等 1.0，否则 0
```

判定档位：

| 分数 | 档位 | 动作 |
|---|---|---|
| ≥ 0.75 | **命中** | 套用该卡 `build.py`，只改参数与素材；交付前按该卡自检指标逐条核对 |
| 0.45 – 0.75 | **近似** | 出具《差异说明》：哪几个字段不一致、差在哪；以命中卡为底改造，改造后**另存新卡**（编号 E21 起），不要覆盖原卡 |
| < 0.45 | **未命中** | 走完整还原流程（同 E01 的录卡流程），产出新卡 |

`confusable_with` 里列出的混淆项，必须人工复核一次再定档。机器分数只作初筛。

### A6 · 出结论（客户可读）

一份结论必须包含四块，缺一不可：

1. **判定**：命中 E0X / 近似 E0X / 未命中，附相似度分数与各字段得分明细
2. **依据**：从对象树里读到的硬证据（"第 2 页存在 group，rot=90；第 3 页同组 rot=180"）
3. **差距**：若为近似，逐条列出与库中卡片的差异（参数级，不是感觉级）
4. **工期与风险**：命中 = 快；未命中 = 需要先录卡再制作，工期翻倍，必须提前告知

---

## 流程 B · `.pdf` 降级反推

1. 导出每页 PNG（1600×900）
2. OCR 取文字与坐标（`ocr-frame`）
3. **对象树不可读，因此只填六个视觉字段**：`primary_component`、`symmetry`、`dominant_effect`、`text_orientation`、`background`、`transition`
4. `component_count` / `grouped` / `motion_driver` 填 `null`，打分时把这三项的权重按比例分摊给其余项
5. 结论里必须写明：**"件型为 PDF，参数级无法还原，只能给出效果级判定"**

## 流程 C · 截图/短视频降级反推

1. 截图 → 直接判视觉指纹；短视频 → 按 2s 步长抽帧，靠帧间差异判 `dominant_effect`
2. 只能判"这是什么效果"，**不能判参数**
3. 结论必须写明：**"仅效果级判定，需客户提供源文件才能进入参数级还原"**

---

## 打分脚本

`library/reverse/match.py`（首次用到时创建）：

```
python match.py --query <case>/fingerprint_query.json --topk 3
```

输出：排名前三的候选、分数、命中/近似/未命中判定、逐字段得分明细。

---

## 反推记录归档

每次反推在 `library/reverse/<日期>_<客户名>/` 下留档：

```
<case>/
├── fingerprint_query.json   # 我抽出来的指纹
├── match_result.json        # 打分结果
├── pages/                   # 逐页 PNG
├── tree_dump.json           # 对象树 dump（A3 的原始输出）
└── conclusion.md            # 给客户的结论
```

归档的意义：客户第二次发同类模板时，可以直接命中上次的记录，不用重跑。
