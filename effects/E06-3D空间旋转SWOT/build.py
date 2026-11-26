# -*- coding: utf-8 -*-
"""E06 · 3D空间旋转（圆角矩形 + 字母剪除 + 旋转切换）

教程：@早晨PPT · 102.9s · 7976 赞
核心：圆角矩形 + 字母剪除成镂空，多页展示，全选后加「切换·旋转」（不是立方体）

用法：
    python build.py .                        # -> E06_stage1.pptx
    powershell merge.ps1 -Pptx E06_stage1.pptx -OutPptx E06.pptx
"""
import os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
PT = 12700
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

BG = "bg3.jpg"            # 森林背景
RECT_X, RECT_Y = 188, 60
RECT_W, RECT_H = 584, 420
CORNER_R = 0.18          # 圆角矩形调整值（18%）
RECT_ALPHA = 70          # 矩形白底不透明度 70%（教程说透明度 30%）
LETTERS = ["S", "W", "O", "T"]
LETTER_FONT = "Arial Black"
LETTER_SIZE = 260
LETTER_COLOR = "1A1A1A"  # 近黑，剪除后透出背景


def add_rect(slide, name):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                Pt(RECT_X), Pt(RECT_Y), Pt(RECT_W), Pt(RECT_H))
    sh.adjustments[0] = CORNER_R
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(255, 255, 255)
    srgb = sh.fill.fore_color._xFill.find(qn("a:srgbClr"))
    srgb.append(srgb.makeelement(qn("a:alpha"), {"val": str(int(RECT_ALPHA * 1000))}))
    sh.line.fill.background()
    sh.name = name
    return sh


def add_letter(slide, letter, name):
    tb = slide.shapes.add_textbox(Pt(0), Pt(0), Pt(RECT_W), Pt(RECT_H))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = letter
    r.font.size = Pt(LETTER_SIZE)
    r.font.bold = True
    r.font.name = LETTER_FONT
    r.font.color.rgb = RGBColor.from_string(LETTER_COLOR)
    tb.name = name
    return tb


def add_text(slide, x, y, w, h, s, size, font="Arial", color="FFFFFF", bold=True,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None, spacing=None):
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


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    blank = prs.slide_layouts[6]

    for i, letter in enumerate(LETTERS):
        s = prs.slides.add_slide(blank)
        s.shapes.add_picture(os.path.join(ASSETS, BG), Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"
        add_rect(s, f"SUB_TRIM_{i+1}")
        add_letter(s, letter, f"SUB_TOOL_{i+1}_1")
        # 左侧文字（SWOT 风格）
        labels = [
            ("Strengths", "优势", "These products deliver outstanding\nperformance, durability, and trust."),
            ("Weaknesses", "劣势", "Areas for improvement remain in\nspeed and flexibility."),
            ("Opportunities", "机会", "Growing demand opens new paths\nfor innovation and reach."),
            ("Threats", "威胁", "Intense competition requires sharper\nfocus and faster response."),
        ]
        title, sub, body = labels[i]
        add_text(s, 58, 118, 110, 38, title, 22, "Arial", "FFFFFF", bold=True, name="TITLE")
        add_text(s, 58, 168, 110, 22, sub, 12, "Arial", "E0E0E0", bold=False, name="SUB")
        add_text(s, 58, 198, 110, 90, body, 10, "Arial", "CCCCCC", anchor=MSO_ANCHOR.TOP,
                 spacing=1.6, name="BODY")
        add_text(s, 58, 480, 110, 16, f"0{i+1}  /  04", 9, "Arial", "999999", name="PAGE")

    dst = os.path.join(OUT, "E06_stage1.pptx")
    prs.save(dst)
    print("saved:", dst, "slides =", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    build()
