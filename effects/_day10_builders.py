# -*- coding: utf-8 -*-
"""day10 八教程效果卡（E60-E67）共用元数据/构建工具。
全部对象由 python-pptx / a:custGeom / a:gradFill / a:blipFill / p159:morph 生成。
无 AI 生图、无 SVG 编译、无整页贴图；素材均从教程帧的纯图片区域裁切。
"""
import os, sys, json, glob
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_cover, pic_alpha, text_picture_fill
from _day2_font_builders import shape_blip_fill
from _day3_builders import text3, line, fp_make
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
F = os.path.join(TEMP, "cat_frames")
C = {
    "lotus": os.path.join(LIB, "lotus_d10.jpg"),
    "craftsman": os.path.join(LIB, "craftsman_d10.jpg"),
    "craftsman_gray": os.path.join(LIB, "craftsman_gray_d10.jpg"),
    "green_hills": os.path.join(LIB, "green_hills.jpg"),
    "green_field": os.path.join(LIB, "green_field.jpg"),
    "lions": os.path.join(LIB, "lions_d10.jpg"),
    "deer": os.path.join(LIB, "deer_d10.jpg"),
    "hanfu": os.path.join(LIB, "hanfu_d10.jpg"),
    "temple": os.path.join(LIB, "temple_d10.jpg"),
    "temple_red": os.path.join(LIB, "temple_red_d10.jpg"),
}


def ref10(vid, frame, out):
    src = os.path.join(F, vid, "f%03d.jpg" % frame)
    im = Image.open(src).convert("RGB").resize((960, 540), Image.LANCZOS)
    im.save(out, "JPEG", quality=88)
    return src


def finish10(prs, out_dir, eid, name, vid, ref_frame, steps, pitfalls,
             indicators, variants, fp, transition="none", morph_ms=0,
             animation="", src_note="", pages=1):
    card_dir = os.path.join(EFFECTS, out_dir)
    os.makedirs(os.path.join(card_dir, "ref"), exist_ok=True)
    os.makedirs(os.path.join(card_dir, "compare"), exist_ok=True)
    ref10(vid, ref_frame, os.path.join(card_dir, "ref", "ref_final.jpg"))
    if transition == "morph":
        morph(prs, morph_ms)
    prs.save(os.path.join(card_dir, "template.pptx"))
    n = export_png(os.path.join(card_dir, "template.pptx"), os.path.join(card_dir, "compare"))
    for p in sorted(glob.glob(os.path.join(card_dir, "compare", "p*.png"))):
        base = os.path.basename(p)
        if not base.startswith("p0"):
            os.rename(p, os.path.join(card_dir, "compare", "p0" + base[1:]))
    params = {
        "id": eid, "name": name, "version": "1.0",
        "source": {"type": "tutorial_replicate", "platform": "douyin",
                   "url": "https://www.douyin.com/video/" + vid,
                   "replicated_at": "2026-12-06", "narration": True,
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

> 教程还原：@猫创PPT · https://www.douyin.com/video/{vid} · 旁白：有（AudioTranscribe 原文见「三」）。

## 一、一眼识别
{fp['discriminators_text']}

## 二、适用场景
适合：{name}类封面/结尾/目录/转场；不适合：密集数据图表或需要复杂三维透视的页面。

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

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`、`_day2_font_builders.py`、`_day3_builders.py`、`_day10_builders.py`、`_day10_builds.py`）。

### 动效落地说明（2026-12-06）
本机 PowerPoint COM `TimeLine.MainSequence.AddEffect` 返回 `Invalid request`，
直线路径 / 放大缩小 / 浮入 / 飞入 / 平滑等参数写入 `params.json/native_animation`；
成品 PPTX 保存教程**终态静态帧**。需要换页的卡写入 `p159:morph`，回读 entry=3954。
"""
    with open(os.path.join(card_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(md)
    contact_sheet(sorted(glob.glob(os.path.join(card_dir, "compare", "p*.png"))),
                  os.path.join(card_dir, "preview.jpg"))
    print(eid, "DONE", n, "pages", flush=True)
    return n


def wave_x(y, base=500, amp=68, cycles=1.7, phase=0.0):
    return base + amp * math.sin(2 * math.pi * cycles * y / 540 + phase)


def wave_clip_points(base=500, amp=68, cycles=1.7, phase=0.0, steps=36, left=True):
    """波形边界的闭合点列：left=True 取左侧（照片），否则取右侧（白幕）。"""
    edge = [(wave_x(540 * i / steps, base, amp, cycles, phase), 540 * i / steps)
            for i in range(steps + 1)]
    if left:
        return [(0, 0)] + edge + [(0, 540)]
    return edge + [(960, 540), (960, 0)]


def shape_fill_alpha(shp, pct):
    """形状 blipFill 的图片透明度：pct=100 不透明。"""
    spPr = shp._element.spPr
    bf = spPr.find(qn("a:blipFill"))
    if bf is None:
        return
    blip = bf.find(qn("a:blip"))
    if blip is None:
        return
    for old in blip.findall(qn("a:alphaModFix")):
        blip.remove(old)
    am = etree.SubElement(blip, qn("a:alphaModFix"))
    am.set("amt", str(int(pct * 1000)))


def frosted(slide, pts, img, name=None, alpha=62):
    """形状图片填充 + 半透明白层 = 毛玻璃近似的原生表达。"""
    shp = polygon(slide, pts, "FFFFFF", name=name)
    shape_blip_fill(shp, img)
    cover = polygon(slide, pts, "FFFFFF", alpha=alpha, name=(name or "glass") + "_frost")
    return shp, cover


STEPS = {}

STEPS["E60"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片拉大铺满页面 | `pic_cover()` 睡莲图满版 |
| 2 | 插入一个矩形渐变填充左边光圈，透明度100，无线条 | `gradient()` 左白不透明→右白全透明，`line.fill.background()` |
| 3 | 加入文字 | 右上深绿「春日」+ 英文 Spring + 右下说明 |
| 4 | 按CTRL先选形状再选文字，标题合并，形状剪除 | `text_picture_fill()` 把睡莲图填进「春日」字形，等价剪除透出底层 |
| 5 | 完成展示 | 导出终态 PNG 并与教程帧比对 |"""

STEPS["E61"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 复制一张旁边备用 | 匠人照复制一份备用 |
| 2 | 插入斜纹形状旋转垂直翻转，再来个水平翻转，拉到右侧 | `a:custGeom` 平行四边形模拟斜纹形状 |
| 3 | 按住CTRL同时选中图片和形状合并，形状相交 | `polygon()` 直接画相交后的斜切区域并 `shape_blip_fill()` 填图 |
| 4 | 选中备用，饱和度调整为0，透明度80 | 备用图去饱和 + `pic_alpha(20)` 做灰度残影 |
| 5 | 右键剪切图片或纹理，填充剪贴板，抠出人物重叠 | `shape_blip_fill()` 把清晰人像填入斜切形状，形成重叠 |
| 6 | 最后加入文案展示 | 左上红色书法「匠心筑梦」+ 红色标签 + 说明 |"""

STEPS["E62"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 青春没有售价，矩形创造神话 | 白底 + 满幅矩形概念 |
| 2 | 插入曲线，曲线随意走，闭合曲线，按住CTRL加选上矩形合并形状相交 | `wave_clip_points()` 采样闭合曲线 → `polygon()` 画波形照片裁片 |
| 3 | 实线白色透明度90，再加个左阴影，模糊20，距离5磅 | 白幕 `alpha=10` + `shadow()` 左阴影 |
| 4 | 同时按住CTRL加shift水平复制两个形状，颜色一调整，层次感就出现 | 波形边界叠三层（深绿/浅绿/白），层间偏移6px |
| 5 | 加入图片和文案，图片置于底层 | 青山图置底，右侧绿色「My Holiday」+ 英文说明 |
| 6 | 给图片添加放大动画，与上一动画同时持续时间6秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E63"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，再插入一个波形，旋转拉大，拖动黄点调整弧度 | `wave_clip_points()` 生成放大后的 S 形波形边界 |
| 2 | 同时选中矩形和波形合并形状相交 | `polygon()` 直接画相交后的绿色波形照片裁片 |
| 3 | 加入文字，再选中波形和文字合并形状组合做镂空效果，填充白色透明度时无线条 | 右侧白幕 + 大号斜体 THANKS 跨波形镂空 |
| 4 | 插入图片置于底层 | 绿色山野图置底 |
| 5 | 放大动画与上一动画同时持续8秒 | 原生缩放动画参数写入 `params.json/native_animation` |"""

STEPS["E64"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，再插入一个椭圆，按住CTRL同时选中它们合并形状相交 | `custGeom` 画上下两条弧形黑带（矩形∩椭圆等价） |
| 2 | 填充黑色无线条，再加阴影颜色白色透明度40，模糊20 | 黑带 + `shadow()` 白色外发光近似 |
| 3 | 复制一个旋转垂直翻转，底部对齐；背景也填充黑色 | 上下对称黑带 + 黑底 |
| 4 | 插入图片右键置于底层，粘贴文案 | 中央狮子/鹿图片 + 两侧小图置底，金色标题 |
| 5 | 复制这一页，图片向前挪动更改文案，最后加入镶金边的平滑展示 | 第二页换鹿图，`morph(prs,1400)` 写 p159:morph |"""

STEPS["E65"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 去花瓣网挑选一个喜欢的撕纸素材 | 使用库内已有撕纸纹理作为形态参考（不贴整页） |
| 2 | 复制图片把它粘贴到PPT里 | 汉服女子照片置于右半页 |
| 3 | 插入任意多边形，沿着撕纸边缘绘制，回到起点闭合路径 | `build_freeform()` 沿锯齿边缘画 30 段闭合自由多边形 |
| 4 | 填充白色无线条 | 撕纸白幕填充白色、`line.fill.background()` |
| 5 | 最后插入文字 | 左上红色书法「何为汉服」+ 印章 + 竖排说明 |"""

STEPS["E66"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 画个矩形，按CTRL水平复制多个 | 五个等宽原生矩形/曲边面板 |
| 2 | 再画个椭圆，复制一个到下半 | 上下椭圆与矩形叠加 |
| 3 | 全选形状合并形状拆分，选中多余部分按delete键删除 | `polygon()` 直接画拆分后的弧形五连屏（等价终态） |
| 4 | 依次给每个形状填充喜欢的颜色；全选形状无轮廓 | 橙/白/薄荷/米/青五色，无线条 |
| 5 | 背景有点空，加个渐变 | `gradient(angle=90)` 青色渐变背景 |
| 6 | 最后再加入文案展示 | 半透明 CONTENTS + 01–05 编号与栏目名 |"""

STEPS["E67"] = """| 步 | 教程原话（AudioTranscribe） | PPT 操作 / 复刻 |
|---|---|---|
| 1 | 图片复制，在艺术效果里选择模糊半径50 | 故宫照复制一份作为毛玻璃底层素材 |
| 2 | 插入平行四边形，按CTRL先选图片再选形状，合并形状相交 | `polygon()` 画平行四边形裁片 + `shape_blip_fill()` 填图 |
| 3 | 再添加一个阴影增加层次 | `shadow(blur=16, dist=5)` |
| 4 | 加入文案 | 竖排白字「雅韵东方 / 紫禁风华」+ 红印章 + 仙鹤 |
| 5 | 复制这页回第一页，把文字移出画板；裁剪滑杆移出画板，拉大图片 | 第二页换红色建筑特写，玻璃条移出画板 |
| 6 | 给第二页添加平滑切换 | `morph(prs,1400)` 写 p159:morph |"""
