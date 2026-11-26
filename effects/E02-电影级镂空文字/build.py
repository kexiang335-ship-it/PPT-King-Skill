# -*- coding: utf-8 -*-
"""E02 电影级镂空文字 · stage1 生成器

产出 E02_stage1.pptx（含 SUB_TRIM_* / SUB_TOOL_* 命名形状），
随后用 merge.ps1 做 COM 布尔剪除，再用 add_morph.py 写平滑切换。

用法：
    python build.py [out_dir]
素材默认取 ../../assets/bg3.jpg，可用环境变量 PPT_ASSETS 覆盖。
"""
import os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
_HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))
BG = os.path.join(ASSETS, "bg3.jpg")

# ---- 参数（改这里即可换主题）----
BANDS = [(0, 280), (260, 280)]      # 上带 / 下带 (top, height)，重叠 20pt
TEXT_Y, TEXT_H = 200, 140
FSIZE = 96
LABEL = "POWERPOINT"
PAGES = [
    dict(dx=(90, -90), bg=(0, 0, W, H)),
    dict(dx=(0, 0),    bg=(-134, -75, 1228, 691)),
    dict(dx=(0, 0),    bg=(0, 0, W, H), out=True),
]


def add_rect(slide, x, y, w, h, fill=None, alpha=None, name=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
        if alpha is not None:
            srgb = sh.fill.fore_color._xFill.find(qn("a:srgbClr"))
            srgb.append(srgb.makeelement(qn("a:alpha"), {"val": str(int(alpha * 1000))}))
    sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def add_text(slide, x, y, w, h, text, size, font="Arial Black",
             color=RGBColor(255, 255, 255), name=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    r = para.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.name = font
    r.font.color.rgb = color
    if name:
        tb.name = name
    return tb


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    blank = prs.slide_layouts[6]

    for cfg in PAGES:
        s = prs.slides.add_slide(blank)
        bx, by, bw, bh = cfg["bg"]
        s.shapes.add_picture(BG, Pt(bx), Pt(by), Pt(bw), Pt(bh)).name = "BG_IMAGE"

        if cfg.get("out"):
            add_rect(s, 0, 0, W, H, RGBColor(0, 0, 0), 28, "BG_DIM")

        for bi, (btop, bhei) in enumerate(BANDS):
            dx = cfg["dx"][bi]
            if cfg.get("out"):
                btop = -bhei - 10 if bi == 0 else H + 10
            add_rect(s, dx, btop, W, bhei, RGBColor(0, 0, 0), None, f"SUB_TRIM_{bi+1}")
            add_text(s, dx, TEXT_Y, W, TEXT_H, LABEL, FSIZE, name=f"SUB_TOOL_{bi+1}_1")

        if cfg.get("out"):
            add_text(s, 0, 196, W, 80, "CINEMATIC", 52, name="TITLE")
            add_text(s, 0, 286, W, 34, "电 影 级 镂 空 开 场", 15,
                     font="思源黑体 CN Normal", color=RGBColor(214, 214, 214), name="SUBTITLE")

    dst = os.path.join(OUT, "E02_stage1.pptx")
    prs.save(dst)
    print("saved:", dst)


if __name__ == "__main__":
    build()
