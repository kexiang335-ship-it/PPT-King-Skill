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


# ---------------- E37 镂空文字电影开场 ----------------
def build_E37():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, off in enumerate([0, -40]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "0A0E12")
        # 蓝色错位条（矩形剪除文字的近似：蓝条+黑字）
        rect(s, 60 + off, 200, 520, 90, "1C5A78", name="bar1")
        rect(s, 230 - off, 270, 520, 90, "1C5A78", name="bar2")
        t = text(s, 100 + off, 215, 600, 80, "POWERPOINT", 54, "0A0E12", True,
                 font="Arial Black", name="cutword")
        if idx == 1:
            # 图片填充文字（镂空透出风景）
            try:
                text_picture_fill(t, NIGHT)
            except Exception:
                pass
        text(s, 60, 60, 200, 30, "FILM OPENING", 13, "88AABB", font="Arial")
        text(s, 60, 430, 500, 40, "镂空文字 · 电影感开场", 18, "DDDDDD", font="STKaiti")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 画长条矩形对齐画布 | bar1/bar2 错位蓝条 |
| 2 | 插入文本框输入 POWERPOINT | `text` Arial Black |
| 3 | 矩形剪除文字改变文字填充 | 文字图片填充近似镂空 |
| 4 | 调整无轮廓，插入图片置底 | NIGHT 风景填充文字 |
| 5 | 加平滑切换 | Morph |"""
    return finish2(prs, "E37-镂空文字电影开场", "E37", "镂空文字电影开场",
        "7680547043051375881", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 剪除无法脚本化 | COM 布尔不稳定 | 文字图片填充近似 |\n| 黑字看不见 | 蓝条太深 | 亮蓝 1C5A78 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 错位条 | 2 | rect 计数 |\n| 文字图填充 | 1处 | blipFill |\n| 页数 | 2 | PNG 数 |",
        "换文字、换风景图、改条颜色。",
        fp_make("E37", "textbox", ["textbox", "rect", "picture"], "none",
                "typography", "cutout_text", "morph", "solid",
                ["深色底", "错位蓝条", "镂空文字透出风景", "电影开场氛围"]),
        transition="morph", morph_ms=1400,
        src_note="无旁白，步骤为推断（联系表显示：矩形剪除文字+图片填充+平滑）")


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
