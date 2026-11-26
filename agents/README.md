# agents/ · 专家团角色定义（快照）

> **这不是权威源。** 权威源在本机插件目录，运行时读的是那一边。

---

## 一、为什么放在仓库里

三个理由：

1. **可移植**：换机器、重装 WorkBuddy 后，专家团配置不会凭空消失
2. **可审阅**：角色定义里写满了本项目的硬规矩（红线、流程、判据），需要能对着看
3. **可版本化**：改动有 diff，不会「某天流程悄悄变了说不清」

---

## 二、权威源位置与同步方向

```
权威源（运行时读这个）
  C:/Users/<user>/.workbuddy/plugins/marketplaces/my-experts/plugins/ppt-order-studio/agents/

快照（本目录，用于存档与分发）
  D:/PPT-Order-Studio/library/agents/
```

**改动流程**：先改权威源 → 验证生效 → 再拷到本目录 → 提交。

反向操作（改本目录再拷回去）只用于**恢复到已知良好状态**。

---

## 三、十二个角色

| 文件 | 角色 | 一句话职责 |
|---|---|---|
| `ppt-order-studio-team-lead.md` | 总控 | 接需求、判件型、派活、把关卡、控交付 |
| `ppt-aesthetic-director.md` | 审美总监 | **必须先检索库选卡**，出定调单，成品终审，有否决权 |
| `ppt-production-master.md` | 制作专家 | **唯一写入者**，逐页手搓 + 每页导出比对 |
| `ppt-rebuild-engineer.md` | 反推工程师 | 客户发模板 → 抽指纹 → 匹配 → 出判定与工期 |
| `ppt-visual-designer.md` | 素材官 | 备素材（实拍/系统图库/形状），**禁生图** |
| `ppt-deai-inspector.md` | 去 AI 味审查官 | `deai_check.py` 15 条扫描，BLOCK 必须为 0 |
| `ppt-ocr-specialist.md` | OCR 专家 | 从图/PDF 提文字与坐标 |
| `ppt-format-converter.md` | 格式转换 | PPTX↔PDF、拆图、页数校验 |
| `ppt-merge-master.md` | 合并专家 | 多份单页合并为终稿，优先 COM 保真 |
| `ppt-watermark-keeper.md` | 水印专家 | 批量水印，原文件永不覆盖 |
| `ppt-delivery-keeper.md` | 交付质检 | 打包、样稿、确认话术、售后 |
| `ppt-channel-scout.md` | 接单侦察 | 渠道找单、话术、报价边界 |

---

## 四、v2 改造后谁变了

| 角色 | 变化 |
|---|---|
| 总控 | 从「11 步模板流程」改为「效果库驱动 + 逐页手搓」，新增反推分支 |
| 审美总监 | 从「自由定调」改为「**必须落到具体卡编号**」，两栏为空即退回 |
| 制作专家 | 从「SVG 编译」改为「editor_sdk 逐页手搓 + 每页比对存档」 |
| 反推工程师 | 由原「PPT 复刻专家」升级，新增六步反推协议与三档判定 |
| 素材官 | 由原「AI 出图师」改写，**摘除生图**，改为实拍/图库/形状化 |

**核心口径**：手搓的价值不是「手动」，是「每页都被单独看过」。所以规则约束的是「有没有逐页确认」，不是「用没用脚本」。

---

## 五、工具注册表

各角色能调什么、哪些已停用，见 [`../references/skills-registry.md`](../references/skills-registry.md)。

**停用清单（任何人不得调用）**：`ppt-master`（SVG 编译）、`dashi-ppt`（固定主题）、`image2-grsai`（AI 生图）、`ppt-restore-skill`（贴图路线）、`shadcn`（无关）。

**不能停的**：`ppt-to-pdf`（导出 PNG 的唯一通道）、`ocr-frame`（PDF/图件反推的唯一手段）。删掉这两个，比对与反推会一起断。
