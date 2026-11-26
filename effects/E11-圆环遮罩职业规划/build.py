# -*- coding: utf-8 -*-
"""E11 · 圆环遮罩连招（职业规划深色模板）

教程：@猫创PPT · 50s · 6.1w 赞（无旁白，纯看帧还原）
核心：深蓝夜雪山底 + 一个巨大黑色圆环（环内透出雪山）+ 橙色标题 + 平滑切换连招。
这是原教程完整 9 页模板的 3 页精华版（封面 / 目录 / 章节）。

用法：python build.py .    -> E11_stage1.pptx
"""
import os, sys, math
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
PT = 12700
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

BG = "night_mountain.jpg"
ORANGE = "E8823A"
DARK = "0A121C"
RING_CX, RING_CY = 620, 270
RING_R = 340          # 环外径半径
RING_IN = 0.78        # 内径比例


def add_text(slide, x, y, w, h, s, size, font="Microsoft YaHei", color="FFFFFF",
             bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None, spacing=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if spacing:
        p.line_spacing = spacing
    r = p.add_run()
    r.text = s
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = font
    r.font.color.rgb = RGBColor.from_string(color)
    if name:
        tb.name = name
    return tb


def add_ring_mask(slide, cx, cy, r_out, r_in, name):
    """黑色圆环：用自由多边形画一个"外圆顺时针 + 内圆逆时针"的环带。"""
    pts = []
    n = 96
    rad = math.pi / 180
    for i in range(n + 1):
        a = 360 * i / n * rad
        pts.append((cx + r_out * math.cos(a), cy + r_out * math.sin(a)))
    for i in range(n, -1, -1):
        a = 360 * i / n * rad
        pts.append((cx + r_in * math.cos(a), cy + r_in * math.sin(a)))
    ffb = slide.shapes.build_freeform(Emu(int(pts[0][0] * PT)), Emu(int(pts[0][1] * PT)), scale=1.0)
    ffb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts[1:]], close=True)
    sh = ffb.convert_to_shape()
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(DARK)
    sh.line.fill.background()
    sh.name = name
    return sh


def add_pill(slide, x, y, w, h, tag, body, tag_color=ORANGE):
    from pptx.enum.shapes import MSO_SHAPE
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.adjustments[0] = 0.5
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string("1A1A1A")
    sh.line.color.rgb = RGBColor.from_string("444444")
    sh.line.width = Pt(0.75)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = Pt(10); tf.margin_right = Pt(6)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = tag
    r1.font.size = Pt(10); r1.font.bold = True
    r1.font.name = "Microsoft YaHei"; r1.font.color.rgb = RGBColor.from_string(tag_color)
    r2 = p.add_run(); r2.text = "  " + body
    r2.font.size = Pt(9); r2.font.name = "Microsoft YaHei"
    r2.font.color.rgb = RGBColor.from_string("CCCCCC")
    return sh


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    blank = prs.slide_layouts[6]

    pages = [
        dict(num="", title="大学生职业生涯规划", sub="CAREER PLANNING", cover=True),
        dict(num="01", title="目录", sub="CONTENTS", cover=False),
        dict(num="02", title="环境分析", sub="ENVIRONMENT ANALYSIS", cover=False),
    ]

    for pi, pg in enumerate(pages):
        s = prs.slides.add_slide(blank)
        # 深色雪山背景
        s.shapes.add_picture(os.path.join(ASSETS, BG), Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"
        # 暗化蒙版
        from pptx.enum.shapes import MSO_SHAPE
        dim = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(W), Pt(H))
        dim.fill.solid(); dim.fill.fore_color.rgb = RGBColor.from_string(DARK)
        srgb = dim.fill.fore_color._xFill.find(qn("a:srgbClr"))
        srgb.append(srgb.makeelement(qn("a:alpha"), {"val": "38000"}))
        dim.line.fill.background(); dim.name = "BG_DIM"

        # 巨大黑色圆环（环内透出雪山）
        cx = RING_CX + (pi - 1) * 40
        add_ring_mask(s, cx, RING_CY, RING_R, RING_R * RING_IN, f"RING_{pi+1}")

        if pg["cover"]:
            add_text(s, 70, 300, 500, 90, pg["title"], 42, "STKaiti", ORANGE,
                     bold=True, name="TITLE")
            add_text(s, 74, 392, 400, 24, pg["sub"], 12, "Arial", "DDDDDD", name="SUB")
        else:
            # 章节大号数字（环内）
            add_text(s, cx - 110, 190, 220, 100, pg["num"], 76, "Arial", "FFFFFF",
                     bold=True, align=PP_ALIGN.CENTER, name="NUM")
            add_text(s, 70, 128, 400, 60, pg["title"], 36, "Microsoft YaHei", ORANGE,
                     bold=True, name="TITLE")
            add_text(s, 74, 192, 300, 20, pg["sub"], 10, "Arial", "BFBFBF", name="SUB")
            if pi == 1:
                # 目录：左侧四个条目
                for i, t in enumerate(["01 自我认知", "02 环境分析", "03 职业定位", "04 执行计划"]):
                    add_text(s, 72, 260 + i * 44, 240, 30, t, 15, "Microsoft YaHei",
                             "FFFFFF", name=f"ITEM_{i+1}")
            else:
                # 章节页：两个胶囊标签
                add_pill(s, 72, 300, 180, 34, "MBTI 类型", "NTJ / ENFP 等")
                add_pill(s, 72, 344, 180, 34, "优势", "逻辑分析、统筹规划")

    dst = os.path.join(OUT, "E11_stage1.pptx")
    prs.save(dst)
    print("saved:", dst, "slides =", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    build()
