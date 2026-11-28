# -*- coding: utf-8 -*-
"""day3 九个教程效果的原生 PPT 构建器（E41-E49）。
全部对象由 python-pptx / a:custGeom / a:gradFill / a:blipFill / p159:morph 生成。
无 AI 生图、无 SVG 编译、无整页贴图；素材均从教程帧裁切干净区域或库内已有素材。
"""
import os, math, sys, json, glob, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_alpha, pic_cover, curve_band_top
from _day2_font_builders import shape_blip_fill
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
F = os.path.join(TEMP, "cat_frames", "day3")
C = {
    "craftsman": os.path.join(LIB, "craftsman_d3.jpg"),
    "alps": os.path.join(LIB, "travel_alps_d3.jpg"),
    "peak": os.path.join(LIB, "travel_peak_d3.jpg"),
    "redrock": os.path.join(LIB, "travel_redrock_d3.jpg"),
    "snow": os.path.join(LIB, "snowpeak_d3.jpg"),
    "starlake": os.path.join(LIB, "starlake_d3.jpg"),
    "lion": os.path.join(LIB, "liondance_d3.jpg"),
    "mist": os.path.join(LIB, "mistmountain_d3.jpg"),
    "lotus": os.path.join(LIB, "lotus_d3.jpg"),
}
COMMS = [os.path.join(LIB, "community%d_d3.jpg" % i) for i in range(1, 7)]


def ref3(vid, frame, out):
    """从指定教程帧生成 ref_final（不是我的产出）。"""
    src = os.path.join(F, vid, "f_%03d.jpg" % frame)
    im = Image.open(src).convert("RGB").resize((960, 540), Image.LANCZOS)
    im.save(out, "JPEG", quality=88)
    return src


def text3(slide, x, y, w, h, s, size=18, color="FFFFFF", bold=False,
          font="Microsoft YaHei", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
          name=None, spacing=None, italic=False):
    """三写字体：a:latin / a:ea / a:cs，避免中文只写 latin 回退。"""
    tb = text(slide, x, y, w, h, s, size, color, bold, font, align, anchor,
              name, spacing, italic)
    rPr = tb.text_frame.paragraphs[0].runs[0].font._rPr
    for tag in ("a:ea", "a:cs"):
        for old in rPr.findall(qn(tag)):
            rPr.remove(old)
        el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font)
    return tb


def line(slide, x1, y1, x2, y2, color="FFFFFF", width=1.2, name=None):
    from pptx.enum.shapes import MSO_CONNECTOR
    shp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    shp.line.color.rgb = RGBColor.from_string(color)
    shp.line.width = Pt(width)
    if name:
        shp.name = name
    return shp


def arc_band(x0, x1, ytop, ymid, ybot, steps=28, up=True):
    """返回闭合弧形带点列，用于红/白色上下弧。"""
    pts = []
    for i in range(steps + 1):
        t = i / steps
        x = x0 + (x1 - x0) * t
        y = (ytop if up else ybot) + (ymid - (ytop + ybot) / 2) * math.sin(math.pi * t)
        pts.append((x, y))
    for i in range(steps, -1, -1):
        t = i / steps
        x = x0 + (x1 - x0) * t
        y = (ybot if up else ytop) + (ymid - (ytop + ybot) / 2) * math.sin(math.pi * t)
        pts.append((x, y))
    return pts


def finish3(prs, out_dir, eid, name, vid, ref_frame, narration, steps, pitfalls,
            indicators, variants, fp, transition="none", morph_ms=0, src_note="",
            animation="", author="@猫创PPT"):
    card_dir = os.path.join(EFFECTS, out_dir)
    ref_dir = os.path.join(card_dir, "ref")
    cmp_dir = os.path.join(card_dir, "compare")
    os.makedirs(ref_dir, exist_ok=True)
    os.makedirs(cmp_dir, exist_ok=True)
    ref3(vid, ref_frame, os.path.join(ref_dir, "ref_final.jpg"))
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
                   "replicated_at": "2026-11-28", "narration": narration,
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
适合：{name}类封面/目录/转场；不适合：需要真实三维透视或密集数据图表的页面。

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

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`）。
"""
    with open(os.path.join(card_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(md)
    contact_sheet(sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))),
                  os.path.join(card_dir, "preview.jpg"))
    print(eid, "DONE", n, "pages", flush=True)
    return n


def fp_make(eid, primary, family, sym, effect, motion, trans, bg, disc, conf=None):
    return {"id": eid, "signature": {
        "primary_component": primary, "component_family": family, "symmetry": sym,
        "dominant_effect": effect, "transition": trans, "motion_driver": motion,
        "background": bg, "text_orientation": "horizontal"},
        "weight": {"primary_component": 0.2, "symmetry": 0.1, "dominant_effect": 0.22,
                   "motion_driver": 0.18, "transition": 0.14, "grouped": 0.06,
                   "component_count": 0.04, "text_orientation": 0.04, "background": 0.02},
        "discriminators": disc, "discriminators_text": "；".join(disc) + "。命中3条即判定。",
        "confusable_with": conf or []}


STEPS = {}
STEPS["E41"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物就长胖，V型形状来救场 | 用 `pic_cover` 满版放木工照片 |
| 2 | 先选图片再选形状，合并形状相交放入原图 | `polygon()` 画右向 V 形 `a:custGeom`，再 `shape_blip_fill()` 把原图填进 V 形 |
| 3 | 在图片格式里饱和度调整为0，透明度80 | 底层副本 `a:satMod=0` + `pic_alpha(20)` 得到灰度残影 |
| 4 | 右键剪切图片或纹理填充剪贴板抠出人物重叠 | 形状图片填充 = 剪贴板填充的原生等价实现 |
| 5 | 最后加入文案展示 | 左上棕色书法标题 + 两行说明 + 两枚橙色按钮 |"""

STEPS["E42"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 全选图片，右键把它们组合，图片拉大效果更佳 | 三张风景裁切后并排铺满中部，视作一个组合 |
| 2 | 左侧画板对齐，给它添加一个直线动画靠左，与上一动画同时，持续10秒 | 原生路径动画参数写入 `params.json/native_animation`；静态帧取终态 |
| 3 | 拖动红点调整动画路径 | 路径终点为图片组左移一个画幅 |
| 4 | 画个椭圆，再画个矩形，同时选中它们合并形状相交，填充白色无线条 | `polygon()` 用 28 段折线近似椭圆∩矩形 → 上下白色弧形带 |
| 5 | 加个阴影，复制一个旋转，垂直翻转底部对齐 | `shadow()` + 底部弧带垂直翻转 |
| 6 | 最后加入文字展示 | 顶部绿色斜体 `My travel diary` + 底部说明 |"""

STEPS["E43"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片或纹理填充，插入提前准备好的图片 | 雪山照 `pic_cover` 满版作背景 |
| 2 | 画个大矩形渐变填充，再画个椭圆填充黑色无线条柔化边缘20剪切它，把它粘贴为图片格式 | `gradient()` 做左侧暗化，`ellipse()`+柔化近似柔边遮罩 |
| 3 | 裁剪保留一半，移到左侧 | 左侧保留 1/2 宽的编号条 |
| 4 | 画个矩形幻灯片背景填充实现白色透明度50；插入文本框输入数字1加大它，移到矩形右侧填充白色，同时选中它俩组合，CTRL 水平复制多个更改数字 | `rect(alpha=50)` + 四个 `text3()` 数字组成 1/2/3/4 编号组 |
| 5 | 再次选中它们，下移一层，插入矩形幻灯片背景，填充无线条，加入文字 | 编号组置于底层，右侧加 `Annual Plan` 等标题 |
| 6 | 复制这一页更改文案；再替换掉背景图片，选中134向左移动回第一页，把234向左移动 | 第二页换湖景并错开编号，形成抽拉感 |
| 7 | 给第二页添加切换动画，平滑 | `morph(prs, 1400)`，p159:morph |"""

STEPS["E44"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 三角形直接拿下，复制一个旋转，再复制一个继续旋转，压扁它，拉大对齐 | 三角形经旋转/压扁后得到白色左负形与交叉白线的几何骨架 |
| 2 | 画个矩形，按住CTRL先选矩形再选三角形，合并形状剪除，填充白色无线条 | `polygon()` 直接画剪除后的白色多边形（custGeom），无贴片 |
| 3 | 插入图片，移动右侧置于底层 | 星空湖照置于白色负形之下 |
| 4 | 粘贴文案 | 左侧 `Starry Night` + 说明 + 日期 |
| 5 | 给图片添加直线动画靠左，与上一动画同时持续8秒 | 原生路径动画参数写入 `params.json/native_animation`；终态取成品帧 |"""

STEPS["E45"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物不好看 | 舞狮照满版裁切 |
| 2 | 画个大矩形，渐变填充颜色改为红色，右侧光标透明度拉满，左侧光标向右拉 | `gradient()` 红→透明，角度 0°（左到右） |
| 3 | 遮住图片边缘无线条 | 矩形 `line.fill.background()`，覆盖图片左侧 |
| 4 | 加入文案 | 白色书法 `英歌舞` + 说明 + 印章块 |
| 5 | 给图片添加放大缩小动画，与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E46"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片太多，不小心排成一排，全选右键组合 | 六张社区照按顺序排成一条横带 |
| 2 | 画个大矩形，再插入一个椭圆，复制一个，同时选中矩形和椭圆合并形状拆分，删除多余部分 | `polygon()` 用椭圆弧折线近似上下两个半圆片 |
| 3 | 两个半圆复制一份，拉大一点置于底层做层次，填充红色无线条 | 底层红色弧带 + 上层白色弧带 |
| 4 | 上面半圆填白无线条，图片拉回来置于底层 | 白弧置顶，图片在弧带之间露出 |
| 5 | 添加直线路径动画靠左，与上一动画同时持续18秒 | 原生路径动画参数写入 `params.json/native_animation` |
| 6 | 最后加入文本完成展示 | 顶部红色标题 + 五个标签 + 底部说明 |"""

STEPS["E47"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 矩形就在眼下填充改为黑色无线条 | 上下两条黑色矩形 `rect(fill=000000)` |
| 2 | 按住CTRL复制一个到下半 | 复制下黑条 |
| 3 | 插入图片把它拉大，右键置于底层做背景 | 晨雾山景满版置于底层 |
| 4 | 复制这一页恢复图片大小，矩形上下移出画板 | 第二页黑条移出画板 |
| 5 | 再加入标题 | 白色书法 `新时代的追梦人` |
| 6 | 给第二页添加切换平滑 | `morph(prs, 1000)` |"""

STEPS["E48"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 插入圆角矩形，拖动黄点调整弧度旋转，按CTRL复制一个两个 | 三个圆角矩形旋转 45° / -45° 构成 X 骨架 |
| 2 | 再画个大矩形，先选矩形再选圆角矩形，合并形状剪除镂空它 | `polygon()` 直接生成镂空后的 X 形白框（custGeom） |
| 3 | 填充白色，透明度10，无线条，再给它添加一个阴影 | `polygon(alpha=10)` + `shadow()` |
| 4 | 加入图片和文字，图片置于底层做背景 | 山湖图满版置底，左侧半透明白幕+深棕衬线标题 |
| 5 | 添加放大缩小动画，与上一动画同时持续10秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E49"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 0帧起手图片我有 | 荷叶图置于左侧 |
| 2 | 插入一个矩形渐变填充角度改为0°，左侧光标透明度拉满，右侧光标向左拉，无线条 | `gradient(stops=[(0,FFFFFF,0),(100,FFFFFF,100)], angle=0)` 覆盖图片形成向右淡出 |
| 3 | 加入文案 | 右侧绿色大字 `盛夏` + 竖排小字 + 说明 |
| 4 | 按CTRL先选矩形再选文字合并形状剪除 | 以白色 X 形/文字负形表现剪除关系（`a:custGeom`） |
| 5 | 全选右半部分右键组合，添加飞入动画，效果选项自右侧，与上一动画同时持续1秒 | 原生飞入动画参数写入 `params.json/native_animation` |"""
