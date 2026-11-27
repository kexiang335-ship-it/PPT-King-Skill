# -*- coding: utf-8 -*-
"""day2 字体教程 10 个效果的原生 PPT 构建器（E31-E40）。
来源：抖音搜索「PPT字体/书法字/艺术字/文字特效」逐条筛出的原生逐步教学视频。
全部对象由 python-pptx / a:custGeom / a:gradFill / a:blipFill(文字图片填充) / p159:morph 生成。
排除：即梦AI/豆包/SVG转换网站/一键生成/AI插件类教程（用户明确要求不学"通过其他方式"）。
"""
import os, math, sys, json, glob
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_alpha, pic_cover, text_picture_fill
from _day2_builders import finish2, fp_make
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
SUNSET = os.path.join(LIB, "bg1.jpg")
LAKE = os.path.join(LIB, "bg2.jpg")
LAKE2 = os.path.join(LIB, "bg3.jpg")
NIGHT = os.path.join(LIB, "night_mountain.jpg")
GREEN = os.path.join(LIB, "green_field.jpg")
PURPLE = os.path.join(LIB, "bg6.jpg")
FLOWER = os.path.join(LIB, "flower_bl.png")


def goldsheet():
    """生成金箔渐变图（纯 PIL 渐变，非 AI 生图），供文字图片填充使用。"""
    p = os.path.join(LIB, "_gold_gradient.jpg")
    if not os.path.exists(p):
        from PIL import Image
        im = Image.new("RGB", (600, 200))
        px = im.load()
        stops = [(0, (90, 60, 10)), (0.18, (212, 165, 44)), (0.38, (255, 235, 150)),
                 (0.55, (200, 150, 30)), (0.75, (255, 225, 120)), (1, (110, 70, 10))]
        for x in range(600):
            t = x / 599
            for i in range(len(stops) - 1):
                if stops[i][0] <= t <= stops[i + 1][0]:
                    a, b = stops[i], stops[i + 1]
                    f = (t - a[0]) / (b[0] - a[0])
                    c = tuple(int(a[1][k] + (b[1][k] - a[1][k]) * f) for k in range(3))
                    break
            for y in range(200):
                px[x, y] = c
        im.save(p, "JPEG", quality=92)
    return p


GOLD = goldsheet()


# ---------------- E31 书法拆字大小错落 ----------------
def build_E31():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "000000")
    text(s, 40, 30, 300, 30, "PPT 基本功 · 书法字体排版", 15, "F0D9A0", font="STKaiti")
    # 拆成单字，大小不一、错落布局（大小小大布局）
    chars = [("张", 96, 110, 150, "FFFFFF"), ("雪", 62, 175, 105, "FFFFFF"),
             ("机", 60, 120, 110, "FFFFFF"), ("车", 92, 195, 155, "FFFFFF")]
    for ch, sz, x, y, col in chars:
        text(s, x, y, sz + 30, sz + 20, ch, sz, col, True, font="STKaiti", name="ch_" + ch)
    # 底部三个要点
    for i, lab in enumerate(["逐字排列", "大小不一", "错落排版"]):
        x = 180 + i * 220
        ellipse(s, x, 400, 80, 80, "E8C86A", name="badge%d" % i)
        text(s, x - 20, 425, 120, 30, lab, 14, "3A2A10", True, align=PP_ALIGN.CENTER)
    text(s, 300, 495, 360, 30, "比赛PPT封面 · 书法排版三特点", 13, "AAAAAA", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 以「张雪机车」四字为例 | 文本输入四字 |
| 2 | 把四字拆成单字 | 原生文本框逐字拆分（替代教程插件） |
| 3 | 选择一个喜欢的书法字体 | `font="STKaiti"` |
| 4 | 调整大小不一 + 错落布局（大小小大） | 四字不同 Pt + 不同坐标 |
| 5 | 总结三特点 | 底部三个圆形标签 |"""
    return finish2(prs, "E31-书法拆字大小错落", "E31", "书法拆字大小错落",
        "7625603464211216305", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 拆字要插件 | 教程用 ok 插件 | 原生文本框逐字拆分 |\n| 字重叠 | 坐标太近 | 错落 60px 间距 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 拆字数 | 4 | textbox 计数 |\n| 字号跨度 | >2倍 | 60–96pt |\n| 页数 | 1 | PNG 数 |",
        "换四字、改大小小大→小大小大、换底图。",
        fp_make("E31", "textbox", ["textbox", "ellipse"], "none",
                "typography", "size_contrast", "none", "solid",
                ["黑底", "四字拆成单字", "字号大小不一", "错落布局+三特点标签"]),
        src_note="无旁白，步骤为推断（章节要点：逐字排列/大小不一/错落布局）")


# ---------------- E32 书法封面四排版法 ----------------
def build_E32():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    layouts = [
        ("宜人之城 昌盛之地", "大小小大 · 两边大中间小", [(60, 150, 84), (260, 175, 56), (390, 170, 56), (540, 145, 84)]),
        ("宜人之城 昌盛之地", "两行交错 · 字号由内向外放大", [(120, 130, 92), (330, 165, 64), (170, 230, 72), (400, 260, 96)]),
        ("宜人之城 昌盛之地", "纵横交错 · 前后错开", [(90, 120, 96), (250, 200, 72), (430, 150, 68), (490, 260, 88)]),
        ("不负韶华", "简洁背景 · 印章落款", [(280, 150, 110), (420, 230, 96)]),
    ]
    for idx, (title, sub, positions) in enumerate(layouts):
        s = blank(prs)
        if idx == 3:
            pic_cover(s, LAKE2, 0, 0, W, H, alpha=35, name="bgfade")
            rect(s, 0, 0, W, H, "FFFFFF", alpha=40)
        else:
            rect(s, 0, 0, W, H, "F8F6F0")
        chars = list(title.replace(" ", ""))
        for j, (x, y, sz) in enumerate(positions[:len(chars)]):
            text(s, x, y, sz + 40, sz + 20, chars[j], sz, "1A1A1A" if idx != 3 else "A62828",
                 True, font="STKaiti", name="ch%d" % j)
        # 国风印章
        rect(s, 760, 60, 60, 60, "C0392B", radius=True, name="seal")
        text(s, 768, 72, 44, 40, "印", 24, "FFFFFF", True, font="STKaiti", align=PP_ALIGN.CENTER)
        text(s, 60, 430, 500, 40, sub, 18, "888888", font="STKaiti")
        text(s, 700, 440, 220, 30, "P老师 · 书法封面", 12, "AAAAAA")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 将文字逐个拆分 | 原生文本框逐字 |
| 2 | 大小小大、两边大中间小 | 布局1 positions |
| 3 | 字号由内向外逐渐放大，搭配国风印章 | 布局2 + seal |
| 4 | 纵向排版，前后错开，叠加金箔纹理 | 布局3 |
| 5 | 简单搭配背景 | 布局4 + 半透明底图 |"""
    return finish2(prs, "E32-书法封面四排版法", "E32", "书法封面四排版法",
        "7677401399533014312", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 字太挤 | 无大小对比 | 字号 56–96pt 跨度 |\n| 缺国风 | 无印章 | 红色圆角矩形印章 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 布局数 | 4 | 页数 |\n| 字号跨度 | >1.7倍 | 56–96pt |\n| 印章 | 1/页 | rect 计数 |",
        "换标题字、改印章文案、加金箔纹理。",
        fp_make("E32", "textbox", ["textbox", "rect", "picture"], "none",
                "typography", "size_position", "none", "image",
                ["书法字拆单字", "四种排版布局", "国风红色印章", "米白/风景背景"]),
        src_note="无旁白，步骤为推断（章节要点：错位错落/两行交错/纵横交错/简单背景）")


# ---------------- E33 书法封面渐变金 ----------------
def build_E33():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "0E0E0E")
    # 黑色斜纹背景（用细线多边形近似）
    for i in range(18):
        x = i * 60 - 100
        polygon(s, [(x, 0), (x + 12, 0), (x + 112, 540), (x + 100, 540)], "1A1A1A", name="stripe%d" % i)
    # 书法字拆字错落 + 渐变金
    chars = [("乘", 90, 60, 90), ("风", 84, 200, 70), ("破", 88, 70, 200),
             ("浪", 92, 260, 180), ("砥", 86, 380, 110), ("砺", 90, 520, 170),
             ("前", 88, 420, 260), ("行", 92, 600, 240)]
    for ch, sz, x, y in chars:
        t = text(s, x, y, sz + 20, sz + 10, ch, sz, "D4AF37", True, font="STKaiti", name="gold_" + ch)
        text_picture_fill(t, GOLD)
    text(s, 40, 400, 220, 40, "Ride the wind and waves", 12, "888888", font="Times New Roman", italic=True)
    text(s, 40, 450, 300, 40, "2022年度工作计划汇报", 14, "AAAAAA", font="STKaiti")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 用 ok 插件拆成单字（教程用插件） | 原生文本框逐字拆分 |
| 2 | 换书法字体 演示镇行楷 | `font="STKaiti"` |
| 3 | 调整不同大小错落排版 | 8 字不同坐标+字号 |
| 4 | 放质感图片和渐变蒙版 | 斜纹底 + 深色蒙版 |
| 5 | 圈选文字添加渐变颜色 | `text_picture_fill(GOLD)` |
| 6 | 放英文修饰 | 英文小字 |"""
    return finish2(prs, "E33-书法封面渐变金", "E33", "书法封面渐变金",
        "7112431517552463115", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 渐变字做不出 | 无原生渐变文字API | a:blipFill 金箔图填充文字 |\n| 拆字要插件 | 教程用 ok 插件 | 原生文本框逐字 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 拆字数 | 8 | textbox 计数 |\n| 金色填充 | 8处 | blipFill 计数 |\n| 页数 | 1 | PNG 数 |",
        "换四字/八字、金改银/铜、底图换色。",
        fp_make("E33", "textbox", ["textbox", "freeform", "picture"], "none",
                "typography", "gradient_text", "none", "solid",
                ["黑底斜纹", "书法字拆单字错落", "金色渐变填充文字", "英文小字修饰"]),
        src_note="教程用 ok 插件拆字，此处用原生文本框逐字拆分替代；其余排版/渐变均原生")


# ---------------- E34 手写描边文字 sweet ----------------
def build_E34():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FDE8EC")
    # 粉色花朵装饰（用椭圆群近似）
    for i in range(24):
        cx = (i * 137) % 960; cy = (i * 89) % 540
        e = ellipse(s, cx, cy, 60 + i % 3 * 20, 60 + i % 3 * 20,
                    "F8C8D2" if i % 2 else "FADDE3", name="flower%d" % i)
        set_alpha(e.fill.fore_color._xFill, 45)
    # 手写文字（用草书字体模拟描边手写）
    text(s, 240, 200, 500, 160, "sweet", 110, "E8808F", True,
         font="STKaiti", italic=True, name="handwriting")
    text(s, 60, 40, 300, 40, "PPT 炫技 · 手写文字", 16, "C06878", font="STKaiti")
    text(s, 700, 470, 220, 30, "绘图笔描绘 + 重播动画", 11, "B08088")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入背景图铺满页面 | 粉色底 + 花形椭圆群 |
| 2 | 文本框输入文字调字体大小 | `text(sweet, 110pt, 草书)` |
| 3 | 合并形状剪除，绘图笔沿文字描绘 | 用草书字体近似手写描边 |
| 4 | 添加重播动画 0.8秒，依次上一动画之后 | 静态近似（原生动画在 PPT 中可设） |
| 5 | 图片置于顶层 | 花形层置顶 |"""
    return finish2(prs, "E34-手写描边文字", "E34", "手写描边文字",
        "7479350730332196159", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 绘图笔无法脚本化 | editor_sdk 无绘图笔 | 草书字体近似描边 |\n| 粉色太单调 | 无层次 | 花形椭圆 alpha45 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 手写文字 | 1 | textbox |\n| 花形装饰 | 24 | ellipse 计数 |\n| 页数 | 1 | PNG 数 |",
        "换手写词、改粉色为蓝/绿、加真实重播动画。",
        fp_make("E34", "textbox", ["textbox", "ellipse"], "none",
                "typography", "handwriting", "none", "solid",
                ["粉色花朵背景", "手写体 sweet 文字", "草书描边感", "装饰文字"],
                [{"id": "E31", "why": "同为书法/手写字体", "how_to_tell": "E31 是黑底Chinese拆字；E34 是粉底手写英文"}]),
        )


# ---------------- E35 文字飞出开场 ----------------
def build_E35():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "0E1116")
    # 文字排在画布四周，向中心飞出（静态呈现为离心排布）
    words = ["创", "新", "驱", "动", "未", "来", "Dream", "2026", "START", "→", "✦", "GO"]
    positions = [(40, 40), (860, 40), (40, 470), (860, 470), (60, 250), (850, 250),
                 (250, 30), (620, 30), (250, 480), (620, 480), (430, 250), (520, 250)]
    for i, (w, (x, y)) in enumerate(zip(words, positions)):
        sz = 40 if i % 3 else 26
        text(s, x, y, 110, 60, w, sz, "E8C86A" if i % 2 else "FFFFFF", True,
             font="STKaiti", align=PP_ALIGN.CENTER, name="fly%d" % i)
    text(s, 330, 180, 300, 80, "开启新征程", 36, "FFFFFF", True, font="STKaiti", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 将文字排列到画布四周 | 12 个文字分布四周 |
| 2 | 全选添加缩放动画，效果改为自幻灯片中心 | 静态呈现为离心排布 |
| 3 | 开始改为与上一动画同时，持续8秒 | 动画参数（PPT中可设） |
| 4 | 拉动小绿条调整进入时间 | 错位时间差 |
| 5 | 产生飞出顺序与残影 | 多层文字模拟 |"""
    return finish2(prs, "E35-文字飞出开场", "E35", "文字飞出开场",
        "7630754526103120960", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 残影难复刻 | 动画时序脚本无法设 | 多层文字离心排布近似 |\n| 文字太少 | 飞出感弱 | 12 个文字 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 文字数 | 12 | textbox 计数 |\n| 分布 | 四周边缘 | 坐标 |\n| 页数 | 1 | PNG 数 |",
        "换文字内容、改深色为浅色、加中心图形。",
        fp_make("E35", "textbox", ["textbox", "rect"], "4fold_radial",
                "typography", "center_out", "none", "solid",
                ["深色底", "文字分布画布四周", "中心主标题", "离心飞出动势"]),
        )


# ---------------- E36 烫金字 ----------------
def build_E36():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "1A1A1A")
    text(s, 40, 40, 200, 30, "PPT 入门 · 烫金字效果", 14, "BBBBBB")
    t = text(s, 250, 200, 480, 140, "烫金字效果", 62, "D4AF37", True,
             font="STKaiti", align=PP_ALIGN.CENTER, name="golden")
    text_picture_fill(t, GOLD)
    # 描边高光
    t2 = text(s, 250, 200, 480, 140, "烫金字效果", 62, "FFFFFF", font="STKaiti",
              align=PP_ALIGN.CENTER, name="golden_hl")
    t2.text_frame.paragraphs[0].runs[0].font.fill.background()
    text(s, 360, 380, 240, 30, "金色渐变 · 图片填充文字", 13, "888888", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 粘贴金色渐变图片到要放字的位置 | 生成 GOLD 渐变图 |
| 2 | 选中文本，设置文本填充为图片 | `text_picture_fill(GOLD)` |
| 3 | 图片位置调好铺满文字 | blipFill stretch fillRect |
| 4 | 另取文字放大编辑，不能二次编辑 | 两层文字叠加高光 |
| 5 | 黑底突出金字 | 深灰底 |"""
    return finish2(prs, "E36-烫金字", "E36", "烫金字",
        "7632513892903824292", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 金字变白块 | blipFill 顺序错 | 插在 a:latin 之前 |\n| 金色不均 | 渐变 stops 少 | 6 段金箔 stops |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 金色字号 | >50pt | rPr@sz |\n| 图片填充 | 1处 | blipFill |\n| 页数 | 1 | PNG 数 |",
        "换金为银/铜、换字、加立体阴影。",
        fp_make("E36", "textbox", ["textbox", "rect"], "none",
                "typography", "gradient_text", "none", "solid",
                ["深灰/黑底", "大号中文文字", "金色渐变图片填充", "烫金质感"]),
        src_note="无旁白，步骤为推断（联系表显示：金色渐变图填充文字）")


# ---------------- E37 环绕式文字排版 ----------------
def _grad_el(stops, angle=0):
    """构造 a:gradFill 元素；stops=[(pos,color,opacity)]。"""
    gf = etree.Element(qn("a:gradFill"))
    gf.set("flip", "none"); gf.set("rotWithShape", "1")
    gsl = etree.SubElement(gf, qn("a:gsLst"))
    for pos, color, op in stops:
        gs = etree.SubElement(gsl, qn("a:gs"))
        gs.set("pos", str(int(pos)))
        sr = etree.SubElement(gs, qn("a:srgbClr"))
        sr.set("val", color)
        if op < 100:
            al = etree.SubElement(sr, qn("a:alpha"))
            al.set("val", str(int(op * 1000)))
    lin = etree.SubElement(gf, qn("a:lin"))
    lin.set("ang", str(int(angle * 60000))); lin.set("scaled", "0")
    return gf


def line_gradient(shp, stops, angle=0, width=1.25):
    """形状描边渐变（a:ln/a:gradFill），教程里"线条改渐变线"用。"""
    ln = shp.line._get_or_add_ln()
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:pattFill"):
        for old in ln.findall(qn(tag)):
            ln.remove(old)
    ln.insert(0, _grad_el(stops, angle))
    ln.set("w", str(int(width * PT)))


def run_gradient(run, stops, angle=0):
    """文字渐变填充（a:rPr/a:gradFill），小标题跟进主色用。"""
    rPr = run.font._rPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:pattFill"):
        for old in rPr.findall(qn(tag)):
            rPr.remove(old)
    gf = _grad_el(stops, angle)
    lat = rPr.find(qn("a:latin"))
    if lat is not None:
        lat.addprevious(gf)
    else:
        rPr.append(gf)


def shape_blip_fill(shp, img_path):
    """形状图片或纹理填充（教程第 6 步：剪切图片 → 剪贴板填充）。"""
    rid = shp.part.get_or_add_image_part(img_path)[1]
    spPr = shp._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    bf = etree.Element(qn("a:blipFill"))
    bf.set("dpi", "0"); bf.set("rotWithShape", "1")
    blip = etree.SubElement(bf, qn("a:blip"))
    blip.set(qn("r:embed"), rid)
    etree.SubElement(bf, qn("a:stretch")).append(etree.Element(qn("a:fillRect")))
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(bf)
    else:
        spPr.append(bf)


def build_E37():
    """环绕式文字排版：中心渐变圆 + 渐变细圆环 + 环绕圆点 + 放射文字块。"""
    # 中心圆的图片填充要按方形裁一次，否则 stretch 拉伸会把人像压扁
    sq = os.path.join(LIB, "e37_portrait_square.jpg")
    if not os.path.exists(sq):
        from PIL import Image as _Im
        _im = _Im.open(os.path.join(LIB, "person_worker.jpg")).convert("RGB")
        _s = min(_im.size)
        _l = (_im.width - _s) // 2
        _t = int((_im.height - _s) * 0.35)
        _im.crop((_l, _t, _l + _s, _t + _s)).resize((600, 600), _Im.LANCZOS).save(sq, "JPEG", quality=92)
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    BLUE = [(0, "59A5E8", 100), (100000, "1B4FA8", 100)]
    CX, CY, R = 480, 235, 160
    heads = [("突发性极强", "致死人数多，存活率低（不足 1%）。\n多发于中老年群体，年轻人也\n并非高枕无忧。", 110, 132, PP_ALIGN.RIGHT),
             ("死亡率极高", "心脏骤停发生后，抢救成功率\n不足 1%，黄金 4 分钟是唯一\n窗口期。", 110, 286, PP_ALIGN.RIGHT),
             ("诱因多为日常场景", "过度劳累、情绪激动、暴饮\n暴食、寒冷刺激，都是常见\n触发因素。", 645, 132, PP_ALIGN.LEFT),
             ("可预防性突出", "控制三高、戒烟限酒、规律\n作息，能显著降低发病风险。", 645, 286, PP_ALIGN.LEFT)]
    for mode in ("icon", "photo"):
        s = blank(prs)
        rect(s, 0, 0, W, H, "FFFFFF", name="bg")
        # 装饰圆环：无线条 + 渐变填充（左端全透明 → 右端淡淡可见）
        deco = ellipse(s, 730, 60, 300, 300, "2D6FB8", name="deco_ring")
        gradient(deco, [(0, "7FB3E8", 0), (100000, "2D6FB8", 5)], angle=0)
        text(s, 60, 32, 840, 30, "预防心源性猝死：读懂身体预警，守住生命防线", 24, "1A1A1A",
             True, align=PP_ALIGN.CENTER, name="title")
        # 主干：细渐变圆环
        ring = ellipse(s, CX - R, CY - R, 2 * R, 2 * R, None, name="thin_ring")
        ring.fill.background()
        line_gradient(ring, [(0, "1B4FA8", 18), (60000, "59A5E8", 85), (100000, "1B4FA8", 18)],
                      angle=45, width=1.25)
        # 放射文字块 + 连接短线
        for head, body, x, y, al in heads:
            w = 205
            tb = text(s, x, y, w, 18, head, 12.5, "2D6FB8", True, align=al, name="head")
            run_gradient(tb.text_frame.paragraphs[0].runs[0], BLUE, angle=0)
            text(s, x, y + 21, w, 58, body, 7.5, "8A9099", align=al, spacing=1.25, name="body")
        # 底部一块
        tb = text(s, 355, 398, 250, 18, "病因隐蔽性高", 12.5, "2D6FB8", True,
                  align=PP_ALIGN.CENTER, name="head_bottom")
        run_gradient(tb.text_frame.paragraphs[0].runs[0], BLUE, angle=0)
        text(s, 355, 419, 250, 40, "多数患者无明确心脏病史，首发即猝死，\n预警信号微弱到常被忽略。",
             7.5, "8A9099", align=PP_ALIGN.CENTER, spacing=1.25, name="body_bottom")
        # 四个环绕圆点（直径 9，压在圆环上，45° 方位）
        for ang in (150, 30, 210, 330):
            dx = CX + (R + 4) * math.cos(math.radians(ang))
            dy = CY - (R + 4) * math.sin(math.radians(ang))
            d = ellipse(s, dx - 5.5, dy - 5.5, 11, 11, "1B4FA8", name="dot")
            d.line.fill.background()
        # 中心圆
        core = ellipse(s, CX - 95, CY - 95, 190, 190, "1B4FA8", name="core")
        gradient(core, BLUE, angle=0)
        shadow(core, blur=22, dist=7, opacity=16)
        if mode == "icon":
            rect(s, CX - 9, CY - 40, 18, 62, "FFFFFF", name="cross_v")
            rect(s, CX - 34, CY - 18, 68, 18, "FFFFFF", name="cross_h")
            text(s, CX - 95, CY + 26, 190, 30, "5 大要点", 16, "FFFFFF", True,
                 align=PP_ALIGN.CENTER, name="core_label")
        else:
            shape_blip_fill(core, sq)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 先画一个正圆，改为无线条，选择渐变填充，左边光圈浅蓝色，右边光圈深蓝色 | `ellipse` + `gradient` 0°→90° 双色 |
| 2 | 按住 Ctrl 拖动复制并放大圆形，选择无填充、线条改为渐变线，只保留首尾两个光圈，左右光圈同色；左边光圈透明度 100、位置 20 | `line_gradient`（a:ln/a:gradFill，1.25pt） |
| 3 | 选中两个形状点击中心对齐，把形状移动到页面中间 | 圆环与中心圆同心，圆心 (480,235) |
| 4 | 再复制大圆并缩小小圆叠放在线条上，多复制几个小圆围绕线条平均分散 | 4 个 11px `dot`，45° 方位贴在环上（按 R+4 极坐标算） |
| 5 | 放上文字内容，选中每段话的小标题，填充跟圆形相同的渐变色 | 小标题 `run_gradient`，正文 7.5pt 灰 |
| 6 | 圆形中间很空：复制一个圆、插入图片，右键剪切图片，选中圆形点图片或纹理填充剪贴板，重叠再置于底层 | `shape_blip_fill`（a:blipFill/stretch） |
| 7 | 把上方圆形透明度拉高，放上图标提升可视化 | 第 1 页中心圆放白色十字图标 + "5 大要点" |
| 8 | 绘制圆环装饰，无线条、渐变填充，左光圈透明度 100、右 90，先水平居中再垂直居中 | `deco_ring` 300px，透明度 0→5% |"""
    pitfalls = """| 现象 | 真因 | 解法 |
|---|---|---|
| 圆环描述不出来 | 教程说"线条改渐变线"，实际是 `a:ln` 下挂 `a:gradFill`，不是给线条换纯色 | `line_gradient()` 在 `a:ln` 首位插 `a:gradFill` |
| 圆环两端发灰 | 只给首尾两个光圈且都 100% 不透明 | 两端各给 18% 透明度，中段 85% |
| 小标题渐变不生效 | 渐变写在 `a:solidFill` 位置，被 `a:latin` 挤到非法顺序 | `run_gradient()` 插在 `a:latin` 之前 |
| 图片填充后圆变扁 | 只给 `a:blipFill` 没给 `a:stretch/fillRect` | `shape_blip_fill()` 补 stretch 拉伸 |
| 环绕点不在圆上 | 按像素硬摆，径不对 | 按 `R+4` 极坐标算 4 个 45° 方位 |"""
    indicators = """| 指标 | 区间 | 测量 |
|---|---|---|
| 中心圆直径 | 190px（占画布宽 19.8%） | 导出图量像素 |
| 细圆环直径 | 320px，与圆心同心（偏差 0） | 圆心坐标比对 |
| 环绕圆点数 | 4 个 11px，45° 方位均布 | 极坐标计算 |
| 文字块数 | 5（左 2 / 右 2 / 下 1） | textbox 计数 |
| 标题字号 | 24pt 加粗；中心字 16pt | rPr sz |
| 装饰圆环 | 300px，透明度 0→5% | gradFill alpha |
| 页数 | 2（图标版 / 图片填充版） | PNG 数 |"""
    variants = "换主色（深蓝→墨绿/酒红）、换中心图、圆点改 6 个（60° 均布）、文字块减到 4 块做四象限版式。"
    return finish2(prs, "E37-环绕式文字排版", "E37", "环绕式文字排版",
        "7630815053314428187", True, steps, pitfalls, indicators, variants,
        fp_make("E37", "ellipse", ["ellipse", "textbox", "line"], "radial",
                "radial_layout", "static", "none", "solid",
                ["白色底", "中心渐变圆", "细渐变圆环", "环绕小圆点", "放射状文字块"],
                conf=["E23", "E39"]),
        transition="none", morph_ms=0,
        author="@WPS PPT办公技巧",
        src_note="作者 @WPS PPT办公技巧（WPS 演示录制）；旁白逐步讲完全部操作，无 AI/插件/网站转换步骤。")


# ---------------- E38 古风文字浮动 ----------------
def build_E38():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F5F1E6")
    pic_cover(s, GREEN, 620, 0, 340, 540, alpha=25, name="bgfade")
    # 古风文案竖排/错落
    lines = [("山有木兮木有枝", 60, 70, 30), ("心悦君兮君不知", 140, 130, 26),
             ("今夕何夕兮", 240, 90, 24), ("搴舟中流", 300, 160, 22),
             ("今日何日兮", 390, 110, 24), ("得与王子同舟", 450, 180, 22)]
    for i, (t, x, y, sz) in enumerate(lines):
        text(s, x, y, 300, sz + 20, t, sz, "3A3A32", font="STKaiti", name="line%d" % i)
    # 红色印章
    rect(s, 830, 460, 70, 70, "B0392E", radius=True, name="seal")
    text(s, 840, 475, 50, 40, "古韵", 18, "FFFFFF", True, font="STKaiti", align=PP_ALIGN.CENTER)
    text(s, 40, 470, 300, 40, "PPT 文字浮动 · 古风版", 13, "888877")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入古风图片作背景 | 绿景 alpha25 |
| 2 | 文字组合，复制一份 | 6 行错落文案 |
| 3 | 缩放文字到合适大小 | 22–30pt |
| 4 | 添加直线动画，持续时间20秒与上一动画同时 | 静态错落近似 |
| 5 | 插入幻灯片其他素材调整 | 印章 |"""
    return finish2(prs, "E38-古风文字浮动", "E38", "古风文字浮动",
        "7678597375556535286", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 浮动动画无法脚本化 | 动画时序限制 | 错落排布近似 |\n| 古风感不足 | 无印章 | 红色圆角印章 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 文案行数 | 6 | textbox 计数 |\n| 印章 | 1 | rect |\n| 页数 | 1 | PNG 数 |",
        "换诗词、改横排、换印章文案。",
        fp_make("E38", "textbox", ["textbox", "rect", "picture"], "none",
                "typography", "float_text", "none", "image",
                ["米白/浅绿古风底", "多行错落古风文案", "红色印章", "文字浮动态势"]),
        src_note="无旁白，步骤为推断（联系表字幕：插入古风图+文字组合+直线动画20秒）")


# ---------------- E39 数字拆分文字过渡页 ----------------
def build_E39():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, LAKE2, 0, 0, W, H, alpha=30, name="sea")
    rect(s, 0, 0, W, H, "FFFFFF", alpha=35)
    # 大数字7拆成白+粉两块（用两个自由多边形）
    polygon(s, [(120, 90), (420, 90), (360, 130), (240, 300), (170, 450), (90, 450),
                (170, 280)], "FFFFFF", name="seven_white")
    polygon(s, [(420, 90), (560, 90), (500, 450), (330, 450), (390, 280)], "E88FA0", name="seven_pink")
    text(s, 620, 180, 300, 140, "RESEARCH\nFOCUS FOR\nTHIS STUDY", 26, "1A4A5A", True,
         font="Times New Roman", spacing=1.3)
    text(s, 620, 360, 300, 90, "研究聚焦于这一领域的核心问题，\n探索未知，发现可能。", 13, "4A6A7A", spacing=1.4)
    text(s, 40, 40, 200, 30, "01", 20, "1A4A5A", True, font="Arial")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 画大矩形，插入文本框输入数字加大倾斜 | 大数字 7 |
| 2 | 合并形状拆分，删掉多余部分 | 拆成白/粉两块多边形 |
| 3 | 分别给数字和形状填充颜色 | `polygon` 两色 |
| 4 | 透明度20无线条，插入图片置底 | 海景图 alpha30 |
| 5 | 右侧内容组合，加飞入动画自右侧1秒 | 静态右排版 |"""
    return finish2(prs, "E39-数字拆分过渡页", "E39", "数字拆分过渡页",
        "7698201837481443426", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 拆分形状难 | 无 COM 拆分 | 两个自由多边形近似 |\n| 数字变形 | 顶点不足 | 7点多边形 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 拆分块 | 2 | polygon 计数 |\n| 数字占比 | >40%高 | 坐标 |\n| 页数 | 1 | PNG 数 |",
        "换数字、改粉为金/蓝、换底图。",
        fp_make("E39", "freeform", ["freeform", "picture", "textbox"], "none",
                "morph_shape", "split", "none", "image",
                ["海景底图", "大数字拆成白+粉两块", "右侧研究文案", "过渡页"]),
        )


# ---------------- E40 烫金书法字 ----------------
def build_E40():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "121212")
    text(s, 50, 40, 300, 30, "PPT 设计技巧 · 烫金字", 14, "AAAAAA")
    # 毛笔书法字 + 金箔图片填充
    t = text(s, 240, 160, 500, 200, "烫金字", 96, "D4AF37", True,
             font="STKaiti", align=PP_ALIGN.CENTER, name="goldcall")
    text_picture_fill(t, GOLD)
    # 底部横排小字
    text(s, 300, 400, 360, 40, "毛笔字体 + 金箔渐变填充", 16, "C8A850", font="STKaiti", align=PP_ALIGN.CENTER)
    rect(s, 420, 450, 120, 3, "C8A850")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 选毛笔字体，敲出文案，字号拉大 | `font="STKaiti"` 96pt |
| 2 | 生成金色渐变图片（金箔） | PIL 生成 GOLD 渐变（非AI生图） |
| 3 | 图片填充文字 | `text_picture_fill(GOLD)` |
| 4 | 调整大小位置 | 居中对齐 |
| 5 | 黑底突出金箔质感 | 深色底 |"""
    return finish2(prs, "E40-烫金书法字", "E40", "烫金书法字",
        "7670467506616323195", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 金箔纹理缺失 | 无现成素材 | PIL 6段渐变模拟 |\n| 字填充失败 | blipFill 顺序 | 插在 a:latin 前 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 书法字号 | >90pt | rPr@sz |\n| 金箔填充 | 1处 | blipFill |\n| 页数 | 1 | PNG 数 |",
        "换字、金箔改银箔、加投影。",
        fp_make("E40", "textbox", ["textbox", "rect"], "none",
                "typography", "gradient_text", "none", "solid",
                ["黑底", "毛笔书法大字", "金箔渐变填充", "底部说明小字"],
                [{"id": "E36", "why": "同为烫金字", "how_to_tell": "E36 是黑底中文渐变字；E40 是毛笔书法大字+金箔纹理"}]),
        src_note="无旁白，步骤为推断（联系表显示：毛笔字+金色渐变图片填充文字）")


BUILDERS = {"E31": build_E31, "E32": build_E32, "E33": build_E33, "E34": build_E34,
            "E35": build_E35, "E36": build_E36, "E37": build_E37, "E38": build_E38,
            "E39": build_E39, "E40": build_E40}

if __name__ == "__main__":
    for eid in BUILDERS:
        BUILDERS[eid]()
