# -*- coding: utf-8 -*-
"""E08 · 圆环四段弧目录

教程：@早晨PPT教学 · 95s · 3.96w 赞
教程做法：圆环 - 水平矩形 - 垂直矩形 → 合并形状·剪除 = 四段弧

实测发现：COM ShapesSubtract 对 DONUT（自带孔的预设形状）剪除不稳定，
且十字矩形会残留。改用 python-pptx build_freeform 直接画 4 段扇环（a:custGeom），
在 PowerPoint 里仍是可用「编辑顶点」调整的原生形状，不是贴图。

用法：
    python build.py .
"""
import os, sys, math
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
PT = 12700
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

BG = "bg3.jpg"

# 4 个圆环（cx/cy 为中心，size = 直径）
RINGS = [
    dict(cx=100, cy=252, size=150, num="01", label="坚守初心"),
    dict(cx=320, cy=252, size=136, num="02", label="攻坚克难"),
    dict(cx=540, cy=252, size=122, num="03", label="实干笃行"),
    dict(cx=760, cy=252, size=108, num="04", label="矢志超越"),
]

GAP_DEG = 9          # 四段弧之间的断口角度
RATIO_IN = 0.72      # 内径 / 外径
SHADOW_BLUR = 60
SHADOW_ALPHA = 20
ARC_SAMPLES = 26


def add_annular_sector(slide, cx, cy, r_out, a0, a1, name):
    """画一段扇环：外弧正向 + 内弧反向，闭合成 a:custGeom。"""
    r_in = r_out * RATIO_IN
    rad = math.pi / 180
    pts = []
    for i in range(ARC_SAMPLES + 1):
        a = (a0 + (a1 - a0) * i / ARC_SAMPLES) * rad
        pts.append((cx + r_out * math.cos(a), cy + r_out * math.sin(a)))
    for i in range(ARC_SAMPLES, -1, -1):
        a = (a0 + (a1 - a0) * i / ARC_SAMPLES) * rad
        pts.append((cx + r_in * math.cos(a), cy + r_in * math.sin(a)))

    ffb = slide.shapes.build_freeform(Emu(int(pts[0][0] * PT)), Emu(int(pts[0][1] * PT)), scale=1.0)
    ffb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts[1:]], close=True)
    sh = ffb.convert_to_shape()
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(255, 255, 255)
    sh.line.fill.background()
    sh.name = name
    return sh


def set_center_shadow(sh, blur_pt, alpha_pct):
    from lxml import etree
    spPr = sh._element.spPr
    spPr.append(etree.fromstring(
        f'<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:outerShdw blurRad="{int(blur_pt * PT)}" dist="0" '
        f'dir="2700000" algn="ctr" rotWithShape="0">'
        f'<a:srgbClr val="000000"><a:alpha val="{int(alpha_pct * 1000)}"/></a:srgbClr>'
        f'</a:outerShdw></a:effectLst>'))


def add_text(slide, x, y, w, h, s, size, font="Arial", color="FFFFFF", bold=True,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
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

    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(W), Pt(78))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0, 0, 0)
    srgb = bar.fill.fore_color._xFill.find(qn("a:srgbClr"))
    srgb.append(srgb.makeelement(qn("a:alpha"), {"val": "70000"}))
    bar.line.fill.background()
    bar.name = "TITLE_BAR"

    segments = [(k * 90 + GAP_DEG / 2, (k + 1) * 90 - GAP_DEG / 2) for k in range(4)]

    for i, R in enumerate(RINGS):
        r_out = R["size"] / 2
        for k, (a0, a1) in enumerate(segments):
            sh = add_annular_sector(s, R["cx"], R["cy"], r_out, a0, a1, f"ARC_{i+1}_{k+1}")
            set_center_shadow(sh, SHADOW_BLUR, SHADOW_ALPHA)
        add_text(s, R["cx"] - 36, R["cy"] - 30, 72, 60, R["num"], 30, "Arial",
                 "FFFFFF", bold=True, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, name=f"NUM_{i+1}")
        add_text(s, R["cx"] - 60, 336, 120, 24, R["label"], 11, "Microsoft YaHei",
                 "FFFFFF", align=PP_ALIGN.CENTER, name=f"LABEL_{i+1}")

    add_text(s, 0, 16, W, 48, "目  录", 32, "Microsoft YaHei", "FFFFFF",
             bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name="TITLE")

    # ---- 第 2/3 页：复制，去文字，环同比放大 + 逐环旋转 ----
    from copy import deepcopy
    for page in (2, 3):
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        from pptx.oxml.ns import qn as _qn
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        for sh in s.shapes:
            el = deepcopy(sh._element)
            # 图片关系重绑定：源 rId -> 目标 rId
            for blip in el.iter(_qn("a:blip")):
                rid = blip.get(_qn("r:embed"))
                if rid and rid in s.part.rels:
                    src_rel = s.part.rels[rid]
                    new_rid = s2.part.relate_to(src_rel._target, RT.IMAGE)
                    blip.set(_qn("r:embed"), new_rid)
            s2.shapes._spTree.insert_element_before(el, "p:extLst")
        # 去文字（NUM/LABEL/TITLE 保留 TITLE 黑条，去掉数字和标签）
        for sh in list(s2.shapes):
            if sh.name.startswith("NUM_") or sh.name.startswith("LABEL_"):
                sh._element.getparent().remove(sh._element)
        # 环放大 + 旋转：page2 = 1.15x + 逐环 30°，page3 = 1.3x + 逐环 60°
        scale = 1.15 if page == 2 else 1.30
        base_rot = 30 if page == 2 else 60
        for i, R in enumerate(RINGS):
            cx, cy = R["cx"], R["cy"]
            for k in range(4):
                nm = f"ARC_{i+1}_{k+1}"
                arc = next((x for x in s2.shapes if x.name == nm), None)
                if arc is None:
                    continue
                arc.rotation = base_rot + i * 15
                # 以环心为中心缩放
                xfrm = arc._element.find(".//" + qn("a:xfrm"))
                if xfrm is not None:
                    off = xfrm.find(qn("a:off"))
                    ext = xfrm.find(qn("a:ext"))
                    if off is not None and ext is not None:
                        ox = int(off.get("x")); oy = int(off.get("y"))
                        w = int(ext.get("cx")); h = int(ext.get("cy"))
                        nw, nh = int(w*scale), int(h*scale)
                        off.set("x", str(int(cx*PT) - (int(cx*PT)-ox)))
                        off.set("x", str(int(ox - (nw-w)/2 + (cx*PT - (ox+w/2))*(1-scale))))
                        off.set("y", str(int(oy - (nh-h)/2 + (cy*PT - (oy+h/2))*(1-scale))))
                        ext.set("cx", str(nw)); ext.set("cy", str(nh))

    dst = os.path.join(OUT, "E08_3p.pptx")
    prs.save(dst)
    print("saved:", dst, "slides =", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    build()
