# 效果卡规范 v1.0

每张效果卡是一个独立目录，路径 `library/effects/Enn-技法名/`。**七个文件缺一不可**，缺任何一个视为未完成，不得登记进 `INDEX.json`。

```
Enn-技法名/
├── card.md            # 人读：识别法 + 场景 + 逐步操作 + 坑 + 自检指标 + 变体
├── params.json        # 机读：全部数值参数
├── fingerprint.json   # 机读：反推匹配用特征
├── build.py           # 可重放：把 params.json 变成成品
├── template.pptx      # 成品：可直接放映，改素材即复用
├── preview.jpg        # 8 页接触表或成品缩略
└── ref/
    ├── ref_final.jpg     # 教程成品的最终帧（比对基准，必须有）
    └── ref_step_*.jpg    # 关键步骤截图（每个关键动作一张）
```

---

## 一、`card.md` 七节结构（顺序不可改）

| 节 | 内容要求 | 不合格示例 |
|---|---|---|
| 一、一眼识别 | 给出 3–5 条可核对的视觉特征，附"命中 3 条以上即判定"的规则 | "看起来很高大上" |
| 二、适用场景 | 适合 / **不适合**（必须写不适合） | 只写适合 |
| 三、逐步操作 | 每步给**可直接执行的工具调用**，含完整参数 | "插入一个圆形" |
| 四、坑 | 表格：现象 / 真因 / 解法，至少 2 条 | "注意细节" |
| 五、自检指标 | 至少 4 条，每条必须有**数值区间 + 测量方法** | "整体要协调" |
| 六、变体方向 | 至少 3 个变体，写清改哪个参数 | 无 |
| 七、文件清单 | 逐文件说明用途 | 无 |

---

## 二、`params.json` 必填字段

```json
{
  "id": "Enn",
  "name": "",
  "version": "1.0",
  "source": { "type": "tutorial_replicate|reverse_engineered|original",
              "platform": "", "url": "", "duration_s": 0, "replicated_at": "" },
  "canvas": { "w": 960, "h": 540, "ratio": "16:9", "unit": "px@96dpi" },
  "geometry": { },
  "shadow": { },
  "text": { },
  "animation": { },
  "transition": { "type": "", "duration_ms": 0, "verified_entry_effect": 0 },
  "assets": { "background": "", "generated": false }
}
```

约束：
- `canvas` 一律 960×540（对应 16:9）。竖版写 540×960。
- `assets.generated` 必须为 `false`。为 `true` 的卡说明主视觉靠生图，与库的原则冲突，退回重做。
- `transition.verified_entry_effect` 必须填实测码（Morph = 3954），没实测填 `null`。

---

## 三、`fingerprint.json` 字段语义

反推匹配靠这张表打分。`weight` 各项之和必须 = 1.0。

| 字段 | 取值范围 | 说明 |
|---|---|---|
| `primary_component` | donut / rect / ellipse / image / chart / text | 画面里体量最大的对象 |
| `component_count` | 整数 | 顶层形状数（组合算 1） |
| `grouped` | bool | 是否存在组合对象 |
| `symmetry` | none / 2fold / 3fold / 4fold_radial / 6fold_radial / mirror | 几何对称性 |
| `dominant_effect` | rotation / translate / scale / fade / reveal / morph_shape / number / particle | 主要动效 |
| `text_orientation` | horizontal / radial / vertical | 文字朝向 |
| `background` | solid / photo / photo_darkened / gradient / none | 背景类型 |
| `transition` | none / fade / push / morph / cube | 页间切换 |
| `motion_driver` | group_rotation_increment / per_element_entrance / coordinate_shift / path_follow | 动效的驱动机制（最关键的一条） |

`discriminators` 写 3–5 条"这个效果区别于同族的独有特征"，供人工复核。
`confusable_with` 写与哪些编号容易混，以及靠什么区分。

---

## 四、`build.py` 约定

- 入口函数 `build(out_path, params, assets)`
- 只调用 `edsdk.py call <tool> ...`，禁止调用 `svg_to_pptx.py` 等编译工具
- 允许 python-pptx 做编辑器不支持的补充（`adjustments`、`a:xfrm@rot`、`p159:morph`），但必须在注释里标明"编辑器无此接口"
- 结尾必须打印自检摘要（六项指标的实测值）

---

## 五、验收清单（新卡入库前逐条打勾）

- [ ] `ref/ref_final.jpg` 存在，且是教程成品帧而非我的产出帧
- [ ] `card.md` 七节齐全，第五节自检指标每条都有数值区间
- [ ] `params.json` 字段完整，`assets.generated == false`
- [ ] `fingerprint.json` 的 `weight` 求和 = 1.0
- [ ] `template.pptx` 能在 PowerPoint 里正常放映，翻页效果真实存在
- [ ] 六项自检指标全部落在合格区间
- [ ] 已登记到 `INDEX.json`，`status` 改为 `done`
