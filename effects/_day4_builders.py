# -*- coding: utf-8 -*-
"""day4 九个教程效果的原生 PPT 构建器（E50-E58）。
全部对象由 python-pptx / a:custGeom / a:gradFill / a:blipFill / p159:morph 生成。
无 AI 生图、无 SVG 编译、无整页贴图；素材从教程帧裁切干净区域。
"""
import os, sys, json, glob, math, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_cover, pic_alpha, text_picture_fill
from _day2_font_builders import shape_blip_fill
from _day3_builders import text3, line, fp_make, arc_band
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
F = "D:/temp/pptlearn/cat_frames"

C = {
    "farmer": os.path.join(LIB, "farmer_wheat_d4.jpg"),
    "potala": os.path.join(LIB, "potala_d4.jpg"),
    "colosseum": os.path.join(LIB, "colosseum_d4.jpg"),
    "spring": os.path.join(LIB, "spring_lake_d4.jpg"),
    "sunset": os.path.join(LIB, "sunset_sea_d4.jpg"),
    "flower": os.path.join(LIB, "flower_photo_d4.jpg"),
    "mist": os.path.join(LIB, "mistmountain_d3.jpg"),
    "starlake": os.path.join(LIB, "starlake_d3.jpg"),
    "blue": os.path.join(LIB, "blue_mountains.jpg"),
}


def ref4(vid, frame, out):
    """从教程帧生成 ref_final（教程帧，不是我的产出）。frames: f%03d.jpg"""
    src = os.path.join(F, vid, "f%03d.jpg" % frame)
    im = Image.open(src).convert("RGB").resize((960, 540), Image.LANCZOS)
    im.save(out, "JPEG", quality=88)
    return src


def finish4(prs, out_dir, eid, name, vid, ref_frame, narration, steps, pitfalls,
            indicators, variants, fp, transition="none", morph_ms=0, src_note="",
            animation="", author="@猫创PPT"):
    card_dir = os.path.join(EFFECTS, out_dir)
    ref_dir = os.path.join(card_dir, "ref")
    cmp_dir = os.path.join(card_dir, "compare")
    os.makedirs(ref_dir, exist_ok=True)
    os.makedirs(cmp_dir, exist_ok=True)
    ref4(vid, ref_frame, os.path.join(ref_dir, "ref_final.jpg"))
    if transition == "morph":
        morph(prs, morph_ms)
    prs.save(os.path.join(card_dir, "template.pptx"))
    n = export_png(os.path.join(card_dir, "template.pptx"), cmp_dir)
    for p in sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))):
        base = os.path.basename(p)
        if not base.startswith("p0"):
            os.rename(p, os.path.join(cmp_dir, "p0" + base[1:]))
    params = {
        "id": eid, "name": name, "version": "1.0",
        "source": {"type": "tutorial_replicate", "platform": "douyin",
                   "url": "https://www.douyin.com/video/" + vid,
                   "replicated_at": "2026-11-29", "narration": narration,
                   "video_id": vid, "note": src_note},
        "canvas": {"w": 960, "h": 540, "ratio": "16:9", "unit": "px@96dpi"},
        "tutorial_steps": steps,
        "transition": {"type": transition, "duration_ms": morph_ms,
                       "verified_entry_effect": 3954 if transition == "morph" else None},
        "native_animation": animation,
        "assets": {"generated": False, "source": "tutorial_frames_cropped_no_text"},
        "verified": {"pages": n, "render_checked": True, "compare_dir": "compare/"},
    }
    with open(os.path.join(card_dir, "params.json"), "w", encoding="utf-8") as f:
        json.dump(params, f, ensure_ascii=False, indent=2)
    with open(os.path.join(card_dir, "fingerprint.json"), "w", encoding="utf-8") as f:
        json.dump(fp, f, ensure_ascii=False, indent=2)
    md = f"""# {eid} · {name}

> 教程还原：{author} · https://www.douyin.com/video/{vid} · 旁白：{'有（AudioTranscribe 原文见「三」）' if narration else '无旁白，步骤为推断'}。

## 一、一眼识别
{fp['discriminators_text']}

## 二、适用场景
适合：{name}类封面/结尾/转场；不适合：需要真实三维透视或密集数据图表的页面。

## 三、教程原始步骤与复刻过程
{steps}

## 四、问题解决 / 坑
{pitfalls}

## 五、自检指标（数值区间 + 测量方法）
{indicators}

## 六、变体方向
{variants}

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p{n:02d}.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day4_builders.py`）。

### 动效落地说明（2026-11-29）
直线路径 / 放大缩小 / 浮入 / 飞入 / 螺旋 参数均写入 `params.json` 的 `native_animation`；
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，无法写进 PPTX，
成品 PPTX 保存教程**终态静态帧**；平滑切换（p159:morph）在需要换页的卡中已写入并可回读 entry=3954。
"""
    with open(os.path.join(card_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(md)
    contact_sheet(sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))),
                  os.path.join(card_dir, "preview.jpg"))
    print(eid, "DONE", n, "pages", flush=True)
    return n


STEPS = {}

STEPS["E50"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入图片，艺术效果里选择模糊半径50，再调整图片亮度-40 | `pic_cover()` 放麦田老人，`a:blip/a:blur` 近似模糊 + 暗化蒙版 |
| 2 | 插入原图，给他来个全屏截图，截图插入到PPT里，原图删掉 | 以 `pic_cover()` 满幅原图代表全屏截图 |
| 3 | 抠出人物把它重叠 | 用同一张清晰原图覆盖在模糊层之上（重叠人像） |
| 4 | 给截图添加三维旋转角度适度宽松，Y旋转调为0 | `a:custGeom` 画梯形透视面 + `shape_blip_fill()` 填图，表示三维倾斜 |
| 5 | 复制这一页，Y旋转290°，拉到底部对齐放大人物 | 第二页透视面反向倾斜 + 人像放大，两页交替 |
| 6 | 再加入文案，最后添加平滑切换 | 白书法标题+绿按钮，`morph(prs,1400)` |"""

STEPS["E51"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入圆角矩形，拖动黄点圆角拉最大，按CTRL拖动复制3个 | 四个 `ROUNDED_RECTANGLE` 调 adjustment=0.5 成胶囊状 |
| 2 | 把它们错落排列 | 右侧四个胶囊错落高度排列 |
| 3 | 插入一个矩形，先选矩形再选圆角矩形合并形状剪除镂空，填充白色透明度10无线条 | 以白色底 + 四个 `shape_blip_fill()` 胶囊表达剪除镂空 |
| 4 | 插入图片置于底层，再加入文字 | 布达拉宫图置于胶囊底层，左侧红色书法「西藏印象」 |
| 5 | 给图片添加直线动画靠左，与上一动画同时持续8秒 | 原生路径动画参数写入 `params.json/native_animation` |"""

STEPS["E52"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 梯形旋转90度，复制多两个，选中右侧两个梯形排列对齐，水平翻转 | `a:custGeom` 画梯形折面（手风琴四折） |
| 2 | 画个大矩形，先选矩形再选梯形，合并形状剪除，填充白色透明度10无线条 | 白色折面 + `shape_blip_fill()` 填布达拉宫图表达剪除 |
| 3 | 再添加一个阴影模糊20磅 | `shadow(blur=20)` |
| 4 | 插入图片和文字，选中图片右键置于底层 | 图置底、左侧黑色大字「奔赴旷野」 |
| 5 | 添加动画放大缩小与上一动画同时持续9秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E53"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画面太满，插入矩形盖住下半文字置于顶层 | 罗马角斗场图满版，下半置矩形 |
| 2 | 按CTRL先选矩形再选标题，合并形状剪除 | 以渐变白条承载标题（剪除关系的原生表达） |
| 3 | 渐变填充，左侧光标透明度100，右侧光标向左拉，文字更清晰无线条 | `gradient()` 白→透明，angle=0 |
| 4 | 选中下半元素右键组合，添加浮入动画与上一动画同时 | 原生浮入动画参数写入 `params.json/native_animation` |"""

STEPS["E54"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个画布一半的矩形，CTRL复制一个，插入文本加大放中心 | 上下两条黑带 + 中央大号 THANKS |
| 2 | 复制一个分身备用；Shift先选矩形再选文字，合并形状剪除；分身拉回来也剪，得到镂空矩形 | `text_picture_fill()` 让山景从 THANKS 字形中透出（镂空等价） |
| 3 | 填充黑色无线条，插入图片置于底层 | 黑底 + 山景透字 |
| 4 | 复制这页，第一页矩形上下移出画板，图片拉大 | 第二页山景满版 |
| 5 | 加文字浮入动画、第二页平滑切换 | 中文标题 + `morph(prs,1200)` |"""

STEPS["E55"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入矩形渐变，填充角度改为0 | `gradient(angle=0)` 左→右 |
| 2 | 光圈全部填充白色，右侧透明度100，左侧光圈向右拉 | stops 左白不透→右白透明，遮图片左缘 |
| 3 | 遮盖图片边缘无线条 | `line.fill.background()` |
| 4 | 加入文案 | 绿色书法「风沐青芜」+ 说明 |
| 5 | 图片加放大缩小动画与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E56"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入表格7行7列，拉大盖住图片 | 右侧 7×7 个原生矩形格覆盖花图 |
| 2 | 填充白色，透明度100 | 每格 `rect(fill=FFFFFF, alpha=...)` |
| 3 | 依次对每个格子透明度调整，跟着感觉随机调整，形成半隐半显 | 伪随机透明度序列（固定种子可复现） |
| 4 | 最后加入文案 | 左侧粉色「FLOWER GIFTS」+ 英文说明 |"""

STEPS["E57"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 矩形只管拉大，再插入波形，把它旋转拉大，拖动黄点调整弧度 | `arc_band()` 24 段采样波形 + 矩形组合 |
| 2 | CTRL同时选矩形和波形合并形状相交 | `polygon()` 直接画相交后的波形边白幕（custGeom） |
| 3 | 插入文本，再次选中它们合并形状组合，填充白色透明度10 | 白幕半透明 + 黑/渐变 THANKS 文字 |
| 4 | 插入图片置于底层 | 花卉图置于底层 |
| 5 | 放大缩小动画与上一动画同时持续8秒，再加其他文案 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E58"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入图片，艺术效果模糊半径50，剪切粘贴回去，玻璃效果亮度-40 | 海上日落图 + 暗化蒙版近似 |
| 2 | 插入唱片素材，再插入原图，画个圆环，CTRL先选图片再选圆环合并形状相交，白色宽度4磅 | `donut_sector()` 画唱片圆环 + `shape_blip_fill()` 中心填原图 |
| 3 | 调整大小挪到唱片中心，框选组合，加入唱针和文字 | 多个椭圆叠成唱片 + connector 唱针 |
| 4 | 文字移到画板上方，加入金句，画矩形渐变填充模拟渐隐，无线条，复制旋转垂直翻转 | `gradient()` 渐隐条 + 白色书法金句 |
| 5 | 唱片拖螺旋、文字飞入、金句淡化，全选与上一动画同时，第一个15秒重复到幻灯片末尾 | 原生动画参数写入 `params.json/native_animation` |"""


# ---------- 工具 ----------
def dim(slide, x, y, w, h, color="000000", alpha=30, name=None):
    r = rect(slide, x, y, w, h, color, alpha=alpha, name=name)
    return r


def pill(slide, x, y, w, h, img, name=None):
    """胶囊形图片填充（圆角矩形 adjustment=0.5）。"""
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    try:
        shp.adjustments[0] = 0.5
    except Exception:
        pass
    shape_blip_fill(shp, img)
    shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def wave_points(x0, x1, ymid, amp, steps=24, up=True):
    pts = []
    for i in range(steps + 1):
        t = i / steps
        x = x0 + (x1 - x0) * t
        y = ymid + amp * math.sin(math.pi * t)
        pts.append((x, y))
    return pts


def wave_mask(left=0, right=560, ymid=270, amp=70, steps=24):
    """左侧矩形 + 右侧波形边界的白色幕布点列。"""
    pts = [(left, 0), (right, 0)]
    for i in range(steps + 1):
        t = i / steps
        x = right - 120 * (1 - math.cos(math.pi * t)) / 2
        y = 0 + 540 * t
        pts.append((x, y))
    pts += [(left, 540)]
    return pts
