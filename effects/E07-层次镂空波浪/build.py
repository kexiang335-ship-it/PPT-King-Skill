# -*- coding: utf-8 -*-
"""E07 层次镂空排版

教程原动作（@感觉鹿PPT 45.8s · 47 万赞）：
  插入矩形 -> 绘制曲线（跟着感觉走）-> 回到起点闭合
  -> 先选矩形再选曲线 -> 合并形状·剪除 -> 无线条 -> 加阴影 模糊 20 磅
  -> 向左拖动复制两个 -> 各填喜欢的颜色 -> 层次就出现了
  -> 插入图片和文字，图片置底做背景
  -> 给图片加直线动画：向右、与上一动画同时、持续 8 秒

本卡只用三步就能做出静态层次：
  ① 矩形 + 曲线闭合，COM 剪除 ② 复制两份并错位 ③ 各填一色

用法：
  python build.py .                          # 生成 E07_stage1.pptx
  powershell merge.ps1 -Pptx E07_stage1.pptx -OutPptx E07.pptx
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

BG = "bg2.jpg"
CARD_W, CARD_H = 1020, 596          # 卡片比画布大，错位后才不会露出边缘
CARD_X, CARD_Y = -30, -28

# 三层：z 序从下到上 = 青 -> 金 -> 米白；wave_dx 越大越"往右探"= 越容易被看见
LAYERS = [
    dict(color="17556B", wave_dx=26, shadow=True),    # 底层：青
    dict(color="A08744", wave_dx=13, shadow=True),    # 中层：金
    dict(color="EDE3D0", wave_dx=0, shadow=True),     # 顶层：米白（承载文字）
]

# 撕口/波浪的控制点（量自参考帧后再平滑）
WAVE = [(878, 0), (766, 58), (708, 148), (744, 232), (856, 300),
        (900, 372), (814, 440), (744, 500), (792, 540)]
CURVE_PTS = 260                      # 采样点数：越多越顺，260 在 960 宽下误差 < 0.4pt


def catmull_rom(pts, n):
    """Catmull-Rom 插值：把手点的折线变成顺滑曲线。"""
    if len(pts) < 3:
        return pts
    p = [pts[0]] + list(pts) + [pts[-1]]
    out = []
    seg_total = len(pts) - 1
    for i in range(n + 1):
        u = i / n * seg_total
        k = min(int(u), seg_total - 1)
        t = u - k
        p0, p1, p2, p3 = p[k], p[k + 1], p[k + 2], p[k + 3]
        t2, t3 = t * t, t * t * t
        out.append(tuple(
            0.5 * ((2 * p1[j]) + (-p0[j] + p2[j]) * t +
                   (2 * p0[j] - 5 * p1[j] + 4 * p2[j] - p3[j]) * t2 +
                   (-p0[j] + 3 * p1[j] - 3 * p2[j] + p3[j]) * t3)
            for j in range(2)))
    return out


def add_polygon(slide, pts_pt, name):
    ffb = slide.shapes.build_freeform(Emu(int(pts_pt[0][0] * PT)),
                                      Emu(int(pts_pt[0][1] * PT)), scale=1.0)
    ffb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts_pt[1:]],
                          close=True)
    sh = ffb.convert_to_shape()
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(255, 255, 255)
    sh.line.fill.background()
    sh.name = name
    return sh


def add_rect(slide, x, y, w, h, color, name, shadow=False, blur=20):
    from pptx.enum.shapes import MSO_SHAPE
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(color)
    sh.line.fill.background()
    sh.name = name
    if shadow:
        from lxml import etree
        from pptx.oxml.ns import nsdecls
        spPr = sh._element.spPr
        spPr.append(etree.fromstring(
            f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="{int(blur*PT)}" '
            f'dist="0" dir="5400000" algn="ctr" rotWithShape="0">'
            '<a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr>'
            '</a:outerShdw></a:effectLst>'))
    return sh


def add_text(slide, x, y, w, h, s, size, font="Arial", color="000000", bold=False,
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
    s = prs.slides.add_slide(prs.slide_layouts[6])

    s.shapes.add_picture(os.path.join(ASSETS, BG), Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"

    # 三层卡片：每层 = 一个大矩形 + 一条闭合曲线，交给 COM 剪除
    for i, L in enumerate(LAYERS):
        add_rect(s, CARD_X, CARD_Y, CARD_W, CARD_H, L["color"], f"SUB_TRIM_{i+1}",
                 shadow=L["shadow"], blur=20)
        dx = L["wave_dx"]
        wave = [(x + dx, y) for x, y in catmull_rom(WAVE, CURVE_PTS)]
        # 曲线闭合到画布右侧之外，与矩形重叠 -> 剪除后形成"被咬掉一口"的卡片
        poly = wave + [(CARD_X + CARD_W + 40, CARD_Y + CARD_H),
                       (CARD_X + CARD_W + 40, CARD_Y)]
        add_polygon(s, poly, f"SUB_TOOL_{i+1}_1")

    # 文案（顶层米白卡片上，左侧）
    add_text(s, 88, 150, 300, 22, "D e s i g n   S k i l l s", 11, "Arial", "5A5145", name="EYEBROW")
    add_text(s, 84, 178, 460, 70, "Gold Shore", 46, "Georgia", "1D2B22", name="TITLE")
    add_text(s, 88, 262, 330, 130,
             "A spring and summer season that still celebrates the soft\n"
             "wilderness and the long light. Golden hours and green shade,\n"
             "collected by the shore in a single, unhurried green.",
             9, "Arial", "4B443B", spacing=1.7, name="BODY")
    add_text(s, 88, 470, 300, 18, "PRESENTER   ·   2026.11.26", 8, "Arial", "6E6558", name="FOOTER")

    dst = os.path.join(OUT, "E07_stage1.pptx")
    prs.save(dst)
    print("saved:", dst, "shapes =", len(s.shapes))


if __name__ == "__main__":
    build()
