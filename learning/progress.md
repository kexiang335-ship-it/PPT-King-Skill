# 猫创PPT 教程学习进度

- 计划生成：2026-11-26
- 视频总数：92（来自 @猫创PPT 抖音主页 sec_user_id=MS4wLjABAAAACtK4Ixdsd5OvhelFC3PvuEgJXCz0xxZHCRVZMj8zNR8）
- 素材目录：D:/temp/pptlearn/cat_videos/（视频）、cat_audio/（音频）、cat_frames/（帧）
- 分批方案：plan.json（按点赞降序分 10 批，每批 8–9 个）

## 已完成（11 张卡，2026-11-26）

| 编号 | 教程 | 点赞 | 视频 ID |
|---|---|---|---|
| E01 | 圆盘四等分旋转 | — | 7602194972120485146 |
| E02 | 电影级镂空文字 | — | 7680547043051375881 |
| E03 | 泪滴镂空排版 | — | 7696323860635146467 |
| E04 | 抽拉错位动画 | 5.1w | 7611922616660513167 |
| E05 | 撕纸风纸带 | 3397 | 7640657567937741753 |
| E06 | 3D空间旋转SWOT | 7976 | 7604856054442151211 |
| E07 | 层次镂空波浪 | 47w | 7690891054883936866 |
| E08 | 圆环四段弧目录 | 3.96w | 7692728200643857714 |
| E09 | 斜纹人物破格 | 34.8w | 7676662175171113913 |
| E10 | 鲜花三层花环 | 7.8w | 7686696125311871354 |
| E11 | 圆环遮罩职业规划 | 6.1w | 7698951349879580323 |

## 待学（88 个）

按 plan.json 的 day1–day10 分批，定时任务每天 21:00 学一批。

## 同步状态（2026-11-27）

- **GitHub**：私有仓库 `kexiang335-ship-it/PPT-King-Skill`，main 分支
  - commit `ddf2675` — 首次推送（README/docs/agents/INDEX + E02–E08）
  - commit `0419f9e` — E09–E11 + INDEX + learning 更新（160 文件，REST Git Data API）
  - commit `b6543fd` — 11 卡三维度复刻手册
  - 推送方式：`D:/temp/pptlearn/gh_push.py`（全量）/ `gh_push_delta.py`（增量，只传变化文件）
- **IMA**：知识库 `PPT接单`（`ima_kb_mcb1aaxH`）→ 文件夹 `PPTKING`（`folder_7531712766569532`）
  - 已写入并验证：`PPTKING-效果库-11卡完整复刻手册.md`（22590 字节，含 11 卡的复刻过程/问题解决/工具步骤）
- **定时任务**：`PPT效果库·每日学10个教程`，ID `e5b6e3fe-288b-4a2f-9f0a-d5517d0eb0dc`，每天 21:00，ACTIVE
- **待补**：E06 旋转切换需 PowerPoint UI 手动加；E11 完整 9 页模板待扩展

## 已完成（day1 · 9 张卡，2026-11-27）

| 编号 | 教程 | 视频 ID | 页数 |
|---|---|---|---|
| E12 | 斜纹人物破格（图片太窄） | 7708723463423366629 | 1 |
| E13 | 曲屏镂空电影结尾 | 7580608612076417765 | 2 |
| E14 | 三角镂空展示 | 7576891519882803813 | 1 |
| E15 | 仿书页渐变书脊 | 7579842710157410161 | 2 |
| E16 | 圆环十字切换 | 7581750914375191857 | 4 |
| E17 | 渐变蒙版图片排版 | 7681501588464737466 | 1 |
| E18 | 菱形镂空金边 | 7652166660166195441 | 2 |
| E19 | 2026镂空数字结尾 | 7592400040464813233 | 2 |
| E20 | 紫色花瓣目录 | 7619662804057281211 | 2 |

- 9 个视频均有旁白，已用 AudioTranscribe 转录原话并写入各卡 card.md 第三步。
- 每页已用 PowerPoint COM 导出 1600×900 PNG，存于各卡 `compare/pNN.png`，并与 `ref/ref_final.jpg` 目视比对。
- 全部素材来自教程干净帧/库内素材，避开文字区；无 AI 生图、无 SVG 编译、无整页贴图。
- 索引 INDEX.md / INDEX.json 已追加至 E20（共 20 卡）。

### day1 同步回执（2026-11-27）

- **GitHub**：私有仓库 `kexiang335-ship-it/PPT-King-Skill` main 分支，增量推送 commit `029be98`（E12–E20 + INDEX + 共用构建器 + 比对图）。
- **IMA**：知识库「PPT接单」→ `PPTKING` 文件夹已写入 `PPTKING-效果库-day1-E12-E20-完整复刻手册.md`（17373 字节，media_type=7 已验证）。
- **本地**：`library/effects/_shared_day1.py` + `_day1_builders.py` 为共用原生构建器；9 张卡的 build.py 均可独立重放。

## 已完成（day2 · 20 张卡，2026-11-27）

| 编号 | 教程 | 来源 | 视频 ID | 页数 | 旁白 |
|---|---|---|---|---|---|
| E21 | 职业生涯规划几何镂空 | @猫创PPT | 7696111941723839226 | 2 | 无（看帧还原） |
| E22 | 舞台聚光灯人物介绍 | @猫创PPT | 7577264803426889201 | 1 | 有 |
| E23 | SUMMARY几何分层开场 | @猫创PPT | 7587240851773607217 | 2 | 有 |
| E24 | 人物拼贴渐变蒙版 | @猫创PPT | 7583891673344740666 | 1 | 有 |
| E25 | 图片虚化蓝条剪除 | @猫创PPT | 7705994913699864933 | 1 | 有 |
| E26 | 曲屏电影结尾 | @猫创PPT | 7661514000224369137 | 1 | 有 |
| E27 | S形曲线镂空中国风 | @猫创PPT | 7670340957632802745 | 1 | 有 |
| E28 | 海滩圆角条斜切封面 | @猫创PPT | 7582956735238245681 | 1 | 有 |
| E29 | 缺角矩形网格镂空 | @猫创PPT | 7592056316149171557 | 1 | 有 |
| E30 | V型人物灰度破格 | @猫创PPT | 7589472145416300794 | 1 | 有 |
| E31 | 书法拆字大小错落 | 抖音字体搜索 | 7625603464211216305 | 1 | 无（看帧还原） |
| E32 | 书法封面四排版法 | 抖音字体搜索 | 7677401399533014312 | 4 | 无（看帧还原） |
| E33 | 书法封面渐变金 | 抖音字体搜索 | 7112431517552463115 | 1 | 有 |
| E34 | 手写描边文字 | 抖音字体搜索 | 7479350730332196159 | 1 | 有 |
| E35 | 文字飞出开场 | 抖音字体搜索 | 7630754526103120960 | 1 | 有 |
| E36 | 烫金字 | 抖音字体搜索 | 7632513892903824292 | 1 | 无（看帧还原） |
| E37 | 环绕式文字排版 | @WPS PPT办公技巧 | 7630815053314428187 | 2 | 有 |
| E38 | 古风文字浮动 | 抖音字体搜索 | 7678597375556535286 | 1 | 无（看帧还原） |
| E39 | 数字拆分过渡页 | 抖音字体搜索 | 7698201837481443426 | 1 | 有 |
| E40 | 烫金书法字 | 抖音字体搜索 | 7670467506616323195 | 1 | 无（看帧还原） |

- 20 卡共 26 页，全部由 `python-pptx` 原生对象生成（`a:custGeom` / `a:gradFill` / `a:blipFill` / `p159:morph`），无 AI 生图、无 SVG 编译、无整页贴图。
- 字体教程（E31–E40）逐条筛过旁白：凡「即梦 AI / 豆包 / AI 生成字体 / SVG 转换网站 / 插件一键」一律排除。
  - 被排除的候选（已下载但未建卡）：7636243384920203968（AI 生成视频）、7550964075157867812（即梦+SVG）、
    7544598605684870458（豆包+SVG）、7664011946055830847（图片转 SVG）、7710268026355982031（AI 视频）、
    7577576821257167290（素材网图片+AI 补字）。
- **E37 返工记录**：初版 E37「镂空文字电影开场」用的是 7680547043051375881，与 E02 是同一条教程（重复卡），已删除重建为
  「环绕式文字排版」（@WPS PPT办公技巧 7630815053314428187），索引/手册/合集/总览同步替换。
- 逐页用 PowerPoint COM 导出 1600×900 PNG 到各卡 `compare/pNN.png`，与 `ref/ref_final.jpg` 并排比对后返工。
- 索引 INDEX.md / INDEX.json 已覆盖 E01–E40 共 40 卡。

### day2 同步回执（2026-11-27）

- **GitHub**：main 分支 commit `4488dd7`（E21–E40 + 索引 + 构建器 + 比对图）；E37 返工后再推一次。
- **IMA**：`PPTKING` 文件夹写入 `PPTKING-效果库-day2-E21-E40-完整复刻手册.md`（media_type=7）。
- **成果目录**：`output/每日学做成品-E21-E40/`（`day2-二十效果合集.pptx` 26 页、`00-二十效果总览.jpg`、`单卡成品/`、`preview/`）。

## 知识回写 · 字体/排版/动效（2026-11-27 14:55）

当天从订单A 三页重制里提炼的结论，已回写进体系并完成双通道同步：

| 文件 | 变更 |
|---|---|
| `docs/07-文字与字体.md` | **新建**：字体名陷阱（STSong≠华文中宋）、本机白名单、三写规则、四级字号、排版纪律、艺术字顺序、回读自检 |
| `docs/05-动效与切换.md` | 追加 五/六/七：新建页默认无转场、动画默认要点击、Ken Burns 写法、回读四值；修正 `p159` 命名空间（2010→2015/09） |
| `docs/03-环境部署.md` | 新增「二·五 字体清单（换机必查）」 |
| `agents/ppt-aesthetic-director.md` | 字体硬标准改为白名单 + `STZhongsong`（原文误写 `STSong`=华文中宋） |
| `agents/ppt-production-master.md` | 补丁 4（字体三写）/ 5（背景慢放大自动播）；故障表 +6 行；红线 +1 |
| `agents/ppt-order-studio-team-lead.md` | 过闸门增第 ④ 项：`font_anim_audit.py` error=0 |
| `agents/ppt-delivery-keeper.md` | 出水印前先跑审计（拦"字体不对/没切换"两类客诉） |
| `skills/ppt-quality-check/` | 新增 `font_anim_audit.py`、`fix_font_anim.py`；SKILL.md 加专项章节 |

验证：`final_before_polish.pptx` FAIL（6 页无转场 + STSong）→ `fix_font_anim.py` 后 PASS → COM 回读 `entry=3954 dur=1.2 anims=1`。

### 同步回执（2026-11-27 14:58）

- **GitHub**：main 提交 `4cbbf4c` —— `docs/07-文字与字体.md`（新增）、`docs/05`、`docs/03`、`README.md`、4 个 agents、`learning/progress.md`，以及新增的 `skills/ppt-quality-check/`（SKILL.md + 3 个脚本）。远端 blob 已核验：docs/07 = 8977B，skills 目录 4 文件齐全。
- **IMA**：知识库「PPT接单」→ `PPTKING` 文件夹新增 `07-文字与字体.md`(8977B)、`05-动效与切换.md`(9976B)、`03-环境部署.md`(6299B)，`media_state=2 / parse_progress=100`。
- **专家包副本**：`plugins/marketplaces/my-experts/ppt-order-studio` 与 `plugins/cache/my-experts/ppt-order-studio/2.6.0` 下的 agents、skills 已同步，md5 四处一致。
- 口径提醒：GitHub/IMA 是**知识快照**；真正被加载的是插件目录的 agents/skills。重打包 `ppt-order-studio.zip` 前，先把这两处副本回灌，否则重装会覆盖回旧版。

## day3 完成记录（2026-11-28）

- 按 `plan.json` 当天批次 day3 处理 9 个视频（@猫创PPT），编号 **E41–E49**，共 11 页。
- 9 条旁白全部由 AudioTranscribe 成功转录，原文保存在 `D:/temp/pptlearn/transcripts_day3/day3_transcripts.md`；
  ffmpeg fps=0.5 抽帧 14–40 帧/条，12 格联系表目视确认成品帧。
- 素材全部从教程帧**无字幕/无 UI 区域**裁切（或用库内已有干净图），鼠标光标用同高度像素复制补掉；
  没有 AI 生图、没有 SVG 编译、没有整页贴图。
- 全部页面由 `python-pptx` 原生对象生成：`a:custGeom` 自由多边形、`a:gradFill` 渐变（注意 stop 位置用 0–100000）、
  `a:blipFill` 形状填图、`a:satMod` 去饱和、`a:alphaModFix` 透明度、三写字体、p159:morph 平滑切换。
- COM `AddEffect` 在本机返回 Invalid request，对象动画参数写入各卡 `params.json/native_animation`，
  PPTX 保存教程终态；E43/E47 的平滑切换已写入并回读 entry=3954。
- 每页用 PowerPoint COM 导出 1600×900 PNG 到 `compare/pNN.png`，逐页与 `ref/ref_final.jpg` 比对并**两轮返工**：
  E41 V形尺寸/标题、E42 图片放大、E43 编号块与终态、E44 白负形顶点、E45 渐变 stop 位置、
  E46 照片带高度、E47 标题字号、E48 换山湖图+X白框、E49 渐变淡出与标题。
- `font_anim_audit.py` 九卡全部 **error=0**（仅字体白名单/静止页 warning）。
- `INDEX.md` / `INDEX.json` 已追加到 49 卡；day3 构建器 `effects/_day3_builders.py` + `_day3_builds.py`，每卡 build.py 可独立重放。
- 同步回执见下节。

### day3 同步回执（2026-11-28）

- **GitHub**：`gh_push_delta.py` 增量推送 main，commit `0a2cd38`（E41–E49 九卡七件套 + 15 张新裁切素材 + 2 个 day3 构建器 + INDEX + progress + day3 手册 + 11 张比对图）。
- **IMA**：知识库「PPT接单」→ `PPTKING` 文件夹写入 `PPTKING-效果库-day3-E41-E49-完整复刻手册.md`（30506 字节，media_type=7）；`get_knowledge_list` 已验证可见。


### day4 完成记录（2026-11-29）

- 判定：距 plan.json 创建日 2026-11-26 为第 4 天 → day4，处理 plan.json 的 9 个视频，编号 E50–E58，共 11 页。
- 9 条旁白全部经 AudioTranscribe 成功转录，原话步骤写入各卡 card.md 第三节；ffmpeg fps=0.5 抽帧 + 12 格联系表，逐条目视比对成品帧。
- 新增 E50–E58 九卡：立体三维旋转图 / 圆角矩形镂空 / 梯形镂空折面 / 矩形剪除渐变遮罩 / 电影式镂空谢幕 / 渐变蒙版补宽 / 表格窗格渐隐 / 波形相交镂空 / 唱片金句结尾。全部原生 PPT 对象（a:custGeom / a:gradFill / a:blipFill / text_picture_fill / p159:morph），无 AI 生图、无 SVG 编译、无整页贴图。
- 素材从教程帧“加字之前”的干净态裁切，避开字幕/侧栏/光标；罗马角斗场与布达拉宫标题为教程源图自带，属设计一部分。构建器 `_day4_builders.py` + `_day4_builds.py`，每卡 build.py 可独立重放。
- 逐页 COM 导出 1600×900 PNG 到 compare/pNN.png，与 ref/ref_final.jpg 并排比对：E51 补淡背景层、E53 ref 改用成品帧 f08、E54 重做“白 THANKS + 山景透字”双层结构并修正文字换行（返工 2 轮）。
- 平滑切换 p159:morph 写入 E50（1400ms）/ E54（1200ms）；其余线性/浮入/缩放/螺旋参数写入 params.json/native_animation（本机 COM AddEffect 返回 Invalid request，成品保存终态静态帧）。
- INDEX.md / INDEX.json 追加到 58 卡；同步回执见下节。


### day4 同步回执（2026-11-29）

- **GitHub**：`gh_push_delta.py` 增量推送 main，commit `27828f5`（E50–E58 九卡七件套 + 11 张比对图 + `_day4_builders.py`/`_day4_builds.py` + 6 张新裁切素材 + INDEX 到 58 卡 + progress + day4 手册）。
- **IMA**：知识库「PPT接单」→ PPTKING 文件夹写入 `PPTKING-效果库-day4-E50-E58-完整复刻手册.md`（24228 字节，media_type=7）；`get_knowledge_list` 已验证可见（列表首位）。

## 2026-12-01 ѧϰ��ִ
- �����μ��������̳� 7656445545343722609������ E59 ����֤�黡��չǽ��ϰ����
- ����ɿɱ༭��̬��ϰ����Ԥ������ά͸�Ӻ�������Ч�Դ����롣
- IMA/GitHub ����δͬ��������Ѳ��ָ��̱��Ϊ������Ʒ��


## day10 完成记录（2026-12-06）

- 判定：plan.json 创建日 2026-11-26，今天为第 10 天 → 处理 day10 批次 8 个视频（编号 E60–E67，共 10 页）；本轮不提前处理后续内容。
- 8 条旁白全部由 AudioTranscribe 成功转录，原文存于 `D:/temp/pptlearn/transcripts_day10/day10_transcripts.md`；ffmpeg fps=0.5 抽帧 15–24 张/条，12 格联系表逐张目视确认成品帧。
- 新增 E60 镂空渐变文字 / E61 斜纹形状高级运用 / E62 波形层次感 / E63 波形镂空结尾 / E64 弧形黑带轮播 / E65 撕纸创意排版 / E66 万能目录页公式 / E67 毛玻璃滑动效果，共 8 卡 10 页。全部为原生 PPT 对象：`a:custGeom` 自由多边形、`a:gradFill` 渐变、`a:blipFill` 图片填充、`text_picture_fill` 文字镂空、`p159:morph` 平滑切换；无 AI 生图、无 SVG 编译、无整页贴图。
- 素材从教程帧的纯图片区域裁切并避开字幕/侧栏/黄色光标/选择手柄（睡莲、匠人、狮子、鹿、汉服、故宫与红墙），统一落 `library/assets/`；构建器 `effects/_day10_builders.py` + `_day10_builds.py`，每卡 build.py 可独立重放。
- 每页由 PowerPoint COM 导出 1600×900 PNG 到 `compare/pNN.png`，与 `ref/ref_final.jpg` 并排比对并返工一轮：E60 标题对比度与白幕、E62 白幕不透明度、E63 波形白幕与 THANKS 拆分、E65 标题字号、E66 面板弧度与编号、E67 毛玻璃宽度与竖排文字。
- E64/E67 已写入 `p159:morph`（1400ms），XML 回读两页均含 morph；其余动画参数写入 `params.json/native_animation`（本机 COM AddEffect 仍返回 Invalid request）。本轮 `font_anim_audit.py` 脚本在已知路径未找到，改以 XML 回读 + 逐页 PNG 目检替代，未发现字体/切换静默失败。
- INDEX.md / INDEX.json 追加至 66 卡（E59 仍是 12-01 的未完成练习卡，未纳入索引）；day10 手册 `PPTKING-效果库-day10-E60-E67-完整复刻手册.md`（25224 字节）已生成。

### day10 同步回执（2026-12-06）

- **GitHub**：`gh_push_delta.py` 增量推送 main，commit `56409d2`（八卡七件套 + 10 张比对图 + 两个 day10 构建器 + 7 张新裁切素材 + INDEX + progress）；本回执追加后需再推一次增量。
- **IMA**：知识库「PPT接单」→ PPTKING 文件夹写入 `PPTKING-效果库-day10-E60-E67-完整复刻手册.md`（media_type=7）；`get_knowledge_list` limit=50 已验证可见（列表首位）。
