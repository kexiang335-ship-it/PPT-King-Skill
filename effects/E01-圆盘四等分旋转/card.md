# E01 · 圆盘四等分旋转

> 左边一个巨大的白纱环带，被两条对角线切成四段，四段文字径向贴附。翻页时整个盘子刚性转 90°，用平滑切换补间角度。

- **难度**：★★☆☆☆（结构简单，但参数容错率低）
- **页数**：8 页成组（1 页骨架 × 8 次旋转）
- **引擎**：对象级编辑器（80 个 `slide_*` 工具），非 SVG 编译路径
- **来源**：抖音《这个PPT演示效果真的太高级了》98.6s，作者用 WPS 演示

---

## 一、一眼识别（客户把模板丢过来时，怎么判断就是这个效果）

命中 **3 条以上**即可判定为 E01：

1. 画面里有一个**中间镂空的环**（不是实心圆、不是饼图），环带宽度约等于半径的 38%
2. 环内能看到**两条正交的对角线**，把环均分成 4 段
3. 四段文字**各自朝向不同**（顶部正立、右侧旋转 90°、底部倒置、左侧转 270°）
4. 每页背景图不同，但圆盘位置纹丝不动
5. 翻页时圆盘是**整体转动**，而不是元素各自飞入

若第 5 条不成立（元素各自飞入），则不是 E01，去看 `E02`。

---

## 二、适用场景

- 四段式内容目录（PART 01–04）
- 四个并列卖点、四种产品线、四个季度
- 需要"翻页有节奏感"的宣讲稿，尤其是 8 页以内的短稿

**不适合**：需要展示数据比例的场合（那是饼图），或超过 8 段的分类（转起来会晕）。

---

## 三、逐步操作（照此执行，不要跳步）

### 步骤 1 · 建画布

```
create_slide file_id=<id>
slide_set_slide_size file_id=<id> aspect_ratio=2      # 2 = 16:9 → 960×540
```

### 步骤 2 · 铺背景 + 压暗蒙版

```
slide_add_image  x=0 y=0 w=960 h=540 image=<风景照 16:9>
slide_add_shape  x=0 y=0 w=960 h=540 shape_type=rect fill_color=0B1118 fill_alpha=40
```

蒙版是必需的。不压暗，背景的亮部会抢走环带的视觉重心，整页立刻失去电影感。

### 步骤 3 · 插环带

```
slide_add_shape x=10 y=12 w=520 h=520 shape_type=donut \
                fill_color=FFFFFF fill_alpha=12 border_color=FFFFFF border_width=0.9
```

**建完后必须单独改内径**（创建时无法设 `adj`）。创建时 `fill_alpha` 上限是 50，高透明度也只能建后再调：

```
slide_set_shape_properties shape_id=<环> fill_alpha=12
```

内径调整走 python-pptx（编辑器无 `adjustments` 接口）：`shape.adjustments[0] = 0.195`

### 步骤 4 · 两条对角线

```
slide_add_line_shape x1=86.2 y1=88.2 x2=453.8 y2=455.8 color=FFFFFF w=0.9
slide_add_line_shape x1=453.8 y1=88.2 x2=86.2 y2=455.8 color=FFFFFF w=0.9
```

端点算法：圆心 (270,272)，环带中线半径 = 260 × (1+0.615)/2 ≈ 182，45° 分量 ≈ 129。
→ (270−129−45, 272−129−45) 到 (270+129+45, 272+129+45)，即上面的四组坐标。

### 步骤 5 · 加投影（这一步决定"浮起来"还是"贴着"）

```
slide_set_shape_properties shape_id=<环> --json \
 '{"shadow":{"enabled":true,"color":"000000","alpha":28,"blur_radius":46,"distance":30,"angle":45}}'
```

字段名是 `blur_radius` / `distance` / `angle`，**不是** `blur` / `dist` / `dir`，写错会静默失败。

### 步骤 6 · 四段文字 + 旋转 + 组合

```
slide_add_text x=215 y=65  w=110 h=24 text="PART 01" font_name="Arial Black" font_size=20 font_color=FFFFFF
slide_add_text x=410 y=260 ... text="PART 02"    # 右侧
slide_add_text x=215 y=455 ... text="PART 03"    # 底部
slide_add_text x=20  y=260 ... text="PART 04"    # 左侧
```

三个外来标签分别旋转：

```
slide_set_shape_properties --json '{"shapes":[
  {"shape_id":"<02>","rotation":90},
  {"shape_id":"<03>","rotation":180},
  {"shape_id":"<04>","rotation":270}]}'
```

然后把环、两线、四文字共 **7 个对象**打成一组：

```
slide_group_shapes shape_ids='["<环>","<线1>","<线2>","<01>","<02>","<03>","<04>"]'
```

### 步骤 7 · 复制并逐页旋转 + 换图

```
slide_duplicate_slide page_indexes='[0]' target_page_index=1   # ×7 次
```

每页：`group.rotation = 90 × 页序`，再删旧图、加新图、置底、改标题。

**关键：角度必须写单调递增的原值**（0/90/180/270/360/450/540/630），不能让它归一化回 0/90/180/270，否则第 4→5 页会反向回转 270°。用 python-pptx 直接写 XML：

```python
xfrm.set('rot', str(page_index * 5400000))   # 5400000 = 90° 的 EMU
```

### 步骤 8 · 平滑切换

编辑器没有切换接口，必须手写 OOXML，插在 `p:cSld` 之后：

```xml
<mc:AlternateContent>
  <mc:Choice Requires="p159">
    <p:transition xmlns:p14="..." p14:dur="1200">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback>
</mc:AlternateContent>
```

---

## 四、三个坑（每个都真实踩过）

| # | 现象 | 真因 | 解法 |
|---|---|---|---|
| 1 | 环带像甜甜圈，显笨 | 用了 donut 默认内径 0.25（内径比 0.5） | `adjustments[0] = 0.195`，内径比 0.615 |
| 2 | 投影完全没出现 | 字段名写成 `blur`/`dir`，被静默忽略 | 用 `blur_radius`/`distance`/`angle` |
| 3 | 第 5 页突然倒转 | 编辑器把旋转角归一化到 0–359 | 直接写 `a:xfrm@rot`，保留 360/450/540/630 |

---

## 五、自检指标（做完必须逐条打勾，任一不过就返工）

| # | 指标 | 合格区间 | 怎么测 |
|---|---|---|---|
| 1 | 环带内径比 | 0.60 – 0.63 | `shape.adjustments[0]` → 内径比 = 1 − 2×adj |
| 2 | 圆盘直径 / 画面高 | 0.94 – 0.98 | 520 / 540 = 0.963 |
| 3 | 压暗后背景最亮处亮度 | ≤ 90 / 255 | 导出 PNG 后取背景区域 max 灰度 |
| 4 | 四段文字字号字重 | 全部 20pt、同一字族 | 读 `run.font.size` |
| 5 | 分割线端点是否落在环带中线 | 偏差 < 3px | 目检 + 坐标核对 |
| 6 | 切换效果码 | EntryEffect = 3954 | PowerPoint COM 读 `SlideShowTransition.EntryEffect` |

第 3 条最容易被忽略：不测这一条，就会做出"背景很漂亮但主体不突出"的版本。

---

## 六、变体方向

| 变体 | 改什么 | 适用 |
|---|---|---|
| 六等分 / 八等分 | `dividers` 增到 3/4 条（每 60°/45° 一条），标签旋转改 0/60/… 或 0/45/… | 多栏目目录 |
| 竖向版（9:16） | 画布 540×960，圆盘 w=h=520 居中，文字移到下方 | 竖屏短视频封面 |
| 无背景纯色版 | 删 `mask`，背景改纯色 `#0B1118`，环带 alpha 提到 20 | 正式商务场合 |
| 反向旋转 | `group_rotation_deg` 取负值序列 | 与前一组页面对冲，形成节奏 |

---

## 七、文件清单

| 文件 | 用途 |
|---|---|
| `params.json` | 全部数值参数，脚本直接读取 |
| `fingerprint.json` | 反推匹配用的特征指纹 |
| `build_pages.py` | 第 2–8 页批量构建（含旋转换图） |
| `polish.py` | 排版微调（字号、行距、内径、线宽） |
| `add_morph.py` | 写入 `p159:morph` 切换 |
| `template.pptx` | 8 页可放映成品，改图改字即可复用 |
| `ref/ref_final.jpg` | 教程成品的最终帧（比对基准） |
| `ref/ref_step_*.jpg` | 教程关键步骤截图 |
| `preview.jpg` | 8 页接触表 |
