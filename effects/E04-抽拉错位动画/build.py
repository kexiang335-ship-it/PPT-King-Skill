# -*- coding: utf-8 -*-
"""E04 抽拉动画 · 生成器（stage1 直接可用，本卡不需要布尔剪除）

教程原动作（@感觉鹿PPT 80.9s）：
  图片填充 -> 矩形加渐变 -> 椭圆填充黑+柔化边缘25磅 -> 右键剪切粘贴为图片
  -> 裁剪一半做阴影 -> 移左侧 -> 矩形幻灯片背景填充+白40
  -> 文本数字1加大放右侧填白 -> 组合 -> Ctrl复制改数字
  -> 全选下移一层 -> 矩形幻灯片背景填充无线条 -> 加文案
  -> 复制页改背景改文案 -> 位移数字 -> 平滑切换

用法：python build.py [out_dir]
"""
import os, sys
from lxml import etree
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn, nsdecls

W, H = 960, 540
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

# ---- 参数（数值来自参考帧逐像素量取，已换算到 960x540）----
STRIP = dict(x=122, w=129)           # 玻璃竖条
EDGE_W = 24                           # 竖条左侧软阴影宽
# (y, 线宽) —— 五条横线，两条短的只到数字右侧，三条长的探出竖条
LINES = [(87, 107), (183, 107), (229, 251), (364, 251), (450, 107)]
# (x, 字顶 y) —— 四个数字，3 号被"抽"到竖条外
NUMS = [(171, 82), (160, 189), (309, 283), (160, 389)]
NUM_SIZE = 120
DARK = 62
GLASS = 38


def _set_fill_xml(sh, xml):
    spPr = sh._element.spPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:pattFill"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    el = etree.fromstring(xml)
    geom = spPr.find(qn("a:prstGeom"))
    spPr.insert(list(spPr).index(geom) + 1, el)


def solid(sh, hexcolor, alpha=None):
    a = f'<a:alpha val="{int(alpha*1000)}"/>' if alpha is not None else ""
    _set_fill_xml(sh, f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{hexcolor}">{a}'
                      f'</a:srgbClr></a:solidFill>')


def gradient(sh, stops, ang_deg=0):
    """stops: [(pos%, 'RRGGBB', alpha%), ...]  ang 0 = 从左到右"""
    gs = "".join(
        f'<a:gs pos="{int(p*1000)}"><a:srgbClr val="{c}">'
        f'<a:alpha val="{int(al*1000)}"/></a:srgbClr></a:gs>'
        for p, c, al in stops)
    _set_fill_xml(sh, f'<a:gradFill {nsdecls("a")} rotWithShape="1"><a:gsLst>{gs}</a:gsLst>'
                      f'<a:lin ang="{int(ang_deg*60000)}" scaled="0"/></a:gradFill>')


def rect(slide, x, y, w, h, name=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def round_rect(slide, x, y, w, h, name=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.adjustments[0] = 0.5
    if name:
        sh.name = name
    return sh


def text(slide, x, y, w, h, s, size, font="Arial", color="FFFFFF", bold=False,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None, spacing=None, alpha=None):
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
    if alpha is not None:
        srgb = r.font.color._xFill.find(qn("a:srgbClr"))
        srgb.append(srgb.makeelement(qn("a:alpha"), {"val": str(int(alpha * 1000))}))
    if name:
        tb.name = name
    return tb


PAGES = [
    dict(bg="bg2.jpg", title="Annual Plan",
         sub="A  Y E A R  I N  F O U R  P A R T S",
         body="Three hundred and sixty five days, arranged into four\n"
              "quiet seasons. Each one a drawer that opens on its own\n"
              "weather, and closes on its own light.",
         dx=[0, 0, 0, 0],           # 初始：全部对齐
         ),
    dict(bg="bg2.jpg", title="Prepare",
         sub="I  A M  T H E  S U B T I T L E",
         body="Journey through mountains and seas. Take in every vista\n"
              "along the way. Leave your worries behind in the wind.\n"
              "Feel each journey with your heart.",
         dx=[-26, -18, 0, 0],    # 1/2/3 左移、4 号留在原位 —— 抽拉错位
         ),
]


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    blank = prs.slide_layouts[6]

    for cfg in PAGES:
        s = prs.slides.add_slide(blank)
        s.shapes.add_picture(os.path.join(ASSETS, cfg["bg"]), Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"
        # ① 压暗（教程用"图片重新着色/压暗"，这里用半透明黑矩形等效）
        solid(rect(s, 0, 0, W, H, "BG_DIM"), "000000", DARK)

        # ② 玻璃竖条：幻灯片背景填充 + 白 40 的等效做法
        solid(rect(s, STRIP["x"], 0, STRIP["w"], H, "GLASS_STRIP"), "FFFFFF", GLASS)
        # ③ 竖条左侧软阴影：横向渐变 黑55 -> 黑0（教程用"裁剪一半的柔化图片"）
        gradient(rect(s, STRIP["x"] - EDGE_W, 0, EDGE_W, H, "GLASS_SHADOW"),
                 [(0, "000000", 0), (100, "000000", 42)], ang_deg=0)

        # ④ 五条横线
        for i, (y, lw) in enumerate(LINES):
            solid(rect(s, STRIP["x"], y, lw, 1.0, f"ROW_LINE_{i+1}"), "FFFFFF", 52)

        # ⑤ 四个数字（3 号在竖条外 = 被抽出的那一屉）
        for i, (nx, ny) in enumerate(NUMS):
            text(s, nx - 6 + cfg["dx"][i], ny - 26, 260, 160, str(i + 1), NUM_SIZE,
                 "Arial Black", "FFFFFF", bold=True, name=f"NUM_{i+1}")

        # ⑥ 右侧文案
        text(s, 470, 138, 430, 62, cfg["title"], 54, "Arial", "FFFFFF", bold=True, name="TITLE")
        pill = round_rect(s, 470, 228, 128, 22, "SUBTITLE_PILL")
        pill.fill.background()
        pill.line.color.rgb = RGBColor(255, 255, 255)
        pill.line.width = Pt(0.75)
        text(s, 470, 232, 128, 16, cfg["sub"], 6.5, "Arial", "D9D9D9",
             align=PP_ALIGN.CENTER, name="SUBTITLE")
        text(s, 470, 282, 362, 130, cfg["body"], 8.5, "Arial", "E6E6E6",
             anchor=MSO_ANCHOR.TOP, name="BODY", spacing=1.75, alpha=92)

    dst = os.path.join(OUT, "E04.pptx")
    prs.save(dst)
    print("saved:", dst, "slides =", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    build()
