# 工具注册表 v3.0（效果库驱动 + 逐页手搓）

> v3.0 核心变化：不再讨论"一个工具挂几个成员"，改为按**是否允许出现在生产链路**做总开关。
> 判定标准只有一条：**它会不会引导产出"规范但单调"的稿子。**

## 零、总开关（先看这个）

| 类别 | 含义 | 允许调用 |
|---|---|---|
| **生产引擎** | 直接写 pptx 对象树 | ✅ 仅 `editor_sdk` |
| **基础设施** | 导出、识别、打包、水印、合并 | ✅ 保留 |
| **已停用** | 编译路径、主题套壳、生图、贴图还原 | ❌ 任何角色不得调用 |
| **只读判据** | 无 CLI 的方法论 | ⚠️ 可引用，不得声称"执行了" |

## 一、生产引擎（唯一）

| 工具 | 说明 | Owner |
|---|---|---|
| **editor_sdk**（workbuddy-pptx 内置） | 80 个 `slide_*` 对象级工具。形状/文字/表格/图表/动画/组合/层级/母版读取全支持 | **仅 `ppt-production-master`** |

> 它不是一个可安装的 skill，是内置引擎的 CLI 包装：`python scripts/edsdk.py call <tool> k=v`。
> 路径随版本变化，用 `ls -d .../workbuddy-builtin/workbuddy-pptx/*/skills/workbuddy-pptx | tail -1` 解析。

## 二、基础设施（保留，删了会断链）

| 工具 | 用途 | 为什么不能删 | Owner |
|---|---|---|---|
| **ppt-to-pdf** | PPTX→PDF→PNG（PowerPoint COM，1600×900） | **渲染比对与反推导图的唯一通道**。删掉 = 没有回环 = 回到"规范但单调" | `ppt-format-converter`（对外）<br>共享：生产专家（自检出图）、反推工程师（导图）、素材官（核对） |
| **ocr-frame** | 图片/PDF 文字与坐标识别（RapidOCR CPU） | 客户发 PDF/截图时，反推的唯一手段 | `ppt-ocr-specialist` |
| **ppt-quality-check** | 空白页/页数/损坏/字体替换 | **仅辅助**。不得替代逐页目检 | `ppt-delivery-keeper`（终检唯一出口）<br>自检：生产专家 |
| **ppt-delivery** | 交付打包 | 接单必需 | `ppt-delivery-keeper` |
| **ppt-merge** | 合并与排序 | 多稿合并 | `ppt-merge-master` |
| **watermark-export** | 批量水印 | 样稿保护 | `ppt-watermark-keeper` |
| `tools/deai_check.py` | 15 条确定性去 AI 味扫描 | 关卡一与关卡三的唯一可执行工具 | 仅 `ppt-deai-inspector` |

## 三、已停用（v3.0 起任何人不得调用）

| 工具 | 停用原因 | 违规后果 |
|---|---|---|
| **ppt-master** | SVG→PPTX 批量编译。产出"每个色块都对、但整体没生命"：一次成稿、无渲染回环、无逐页确认 | 返工整册 |
| **dashi-ppt** | 12 套固定主题，主色只能在基底上微调。指定红/墨绿等主色时会渲出彩虹色块 | 返工整册 |
| **image2-grsai** | AI 生图。主视觉靠摄影素材与形状，不靠生成 | 返工该页 |
| **ppt-restore-skill** | 图片稿 AI 还原 = 贴图路线，与"不许贴图"红线冲突 | 返工该页 |
| **shadcn** | React 组件库，与 PPT 无关 | — |

> **给用户的一句话解释**：真正要用的不是"skill"，是 `editor_sdk` 那 80 个对象级工具。
> 技能只是外围工序。**把 skill 全删会拆掉导出与识别通道，反推和比对就都断了。**
> 所以是"停用五个，保留六个"，不是"全部去掉"。

## 四、只读判据（可引用，不得声称执行）

| 名称 | 用于 | 限制 |
|---|---|---|
| `humanizer` | 中文去 AI 味写作方法论 | 无 CLI，执行者是模型本身 |
| `impeccable` | 版面品位准则 | 无 CLI |
| `design-taste-frontend` | anti-slop 规则 | 无 CLI，且"响应式/hover"条目对 PPT 不适用 |
| `dashi-ppt` 的 `layout-query` | **仅查构图语言**（栅格、留白节奏、页型） | 可执行，但**不得用它的配色出稿** |

## 五、效果库（v3.0 新增的核心资产，不是 skill）

| 资产 | 路径 | 说明 |
|---|---|---|
| 效果库根 | `D:/PPT-Order-Studio/library/` | 技法卡唯一存放地 |
| 人读索引 | `library/INDEX.md` | 技法总表 + 三种用法 |
| 机读索引 | `library/INDEX.json` | 反推匹配数据源 |
| 卡片规范 | `library/_template/card.schema.md` | 七文件规范 + 验收清单 |
| 反推协议 | `library/reverse/README.md` | 六步协议 + 打分规则 + 三档判定 |
| 反推匹配器 | `library/reverse/match.py` | `--query <fp.json> --topk 3` |

## 六、成员 ↔ 工具归属（v3.0）

| 成员 | 可用 | 不可用 |
|---|---|---|
| ppt-order-studio-team-lead | 全团调度，不直接生产 | 任何写入 |
| ppt-rebuild-engineer | python-pptx、`match.py`、`ocr-frame`、`ppt-to-pdf` | editor_sdk（不写稿） |
| ppt-aesthetic-director | `library/`、`dashi-ppt`（仅 layout-query） | editor_sdk、生图 |
| ppt-visual-designer | 系统图库、客户素材、`ppt-to-pdf`（核对） | `image2-grsai`（已停用）、editor_sdk |
| ppt-production-master | **editor_sdk**、`ppt-to-pdf`、`ppt-quality-check` | ppt-master、image2-grsai |
| ppt-deai-inspector | `deai_check.py` | 一切写入 |
| ppt-ocr-specialist | `ocr-frame` | 其他 |
| ppt-format-converter | `ppt-to-pdf` | 其他 |
| ppt-merge-master | `ppt-merge` | 其他 |
| ppt-watermark-keeper | `watermark-export` | 其他 |
| ppt-delivery-keeper | `ppt-delivery`、`ppt-quality-check` | 生产工具 |
| ppt-channel-scout | 方法论 references | 一切技术工具 |

## 七、运行环境

| 环境 | 路径 | 用途 |
|---|---|---|
| D 盘 python314 | `D:/Apps/python314/python.exe` | python-pptx / Pillow / PyMuPDF / pywin32 / lxml |
| python-ocr venv | `D:/PPT-Order-Studio/environments/python-ocr/Scripts/python.exe` | RapidOCR + PyMuPDF（3.10，CPU） |
| PowerPoint COM | Office 16.0（本机已装） | 渲染导出、切换验证、合并 |
| LibreOffice | **本机不存在**，`ppt-to-pdf` 自动降级到 COM | — |

## 八、变更纪律

改本表必须同步三处：`agents/*.md` 的 `skills:` 字段、各成员正文的"可用工具"、本表第六节。漏一处会出现"文档说停用、成员照旧调用"的漂移。
