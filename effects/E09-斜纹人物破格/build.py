# -*- coding: utf-8 -*-
"""E09 · 斜纹人物破格展示

教程：@猫创PPT · 34s · 34.8w 赞
旁白：「图片不够宽，拉伸人物就长胖。插入斜纹形状，拖动黄点调整宽度，向右旋转放到右侧，
按 CTRL 先选图片再选形状，合并形状相交，抠出人物，把它们重叠，再次插入原图，
饱和度调整为0，透明度80。右键剪切图片或纹理填充，把它变成背景，最后加入文案。」

核心：左侧灰度淡底（整图去色+80%透明）+ 右侧彩色人物破格（斜切边界）+ 红色书法标题。

用法：python build.py .    -> E09.pptx
"""
import os, sys
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
PT = 12700
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

FULL = "worker_full.jpg"       # 完整图（做灰度底）
PERSON = "person_worker.jpg"   # 裁出的人物（做破格彩图）

RED = "B81C22"                 # 中国红
DARK_RED = "8E1419"


def add_text(slide, x, y, w, h, s, size, font="Microsoft YaHei", color="1A1A1A",
             bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None, spacing=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if spacing: p.line_spacing = spacing
    r = p.add_run()
    r.text = s
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = font
    r.font.color.rgb = RGBColor.from_string(color)
    if name:
        tb.name = name
    return tb


def set_pic_alpha(sh, alpha_pct):
    """给图片加 alpha（不透明度）。"""
    blipFill = sh._element.blipFill
    blip = blipFill.find(qn("a:blip"))
    if blip is not None:
        al = blip.makeelement(qn("a:alpha"), {"val": str(int(alpha_pct * 1000))})
        blip.append(al)


def grayscale_picture(slide, path, x, y, w, h):
    """插图片并加饱和度 0 的效果（模拟教程的饱和度调整）。"""
    sh = slide.shapes.add_picture(path, Pt(x), Pt(y), Pt(w), Pt(h))
    # 去色改用 PIL 预处理（worker_gray.jpg），这里只插图片
    return sh


def add_slash_person(slide, path):
    """右侧人物破格：用图片填充一个斜切多边形（原生 custGeom + 图片填充）。"""
    # 斜切边界：从 (0.52W, 0) 到 (0.78W, H)，右侧全保留
    pts = [(0.52 * W, 0), (W, 0), (W, H), (0.78 * W, H)]
    from pptx.oxml.ns import nsdecls
    from lxml import etree
    ffb = slide.shapes.build_freeform(Emu(int(pts[0][0] * PT)), Emu(int(pts[0][1] * PT)), scale=1.0)
    ffb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts[1:]], close=True)
    sh = ffb.convert_to_shape()
    # 图片填充：用 a:blipFill 替换 a:solidFill
    spPr = sh._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    # 添加图片关系
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    img_part = slide.part.get_or_add_image_part(os.path.join(ASSETS, PERSON))[0]
    rid = slide.part.relate_to(img_part, RT.IMAGE)
    blipfill = etree.fromstring(
        f'<a:blipFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'rotWithShape="1">'
        f'<a:blip r:embed="{rid}"/>'
        f'<a:stretch><a:fillRect/></a:stretch></a:blipFill>')
    geom = spPr.find(qn("a:custGeom")) or spPr.find(qn("a:prstGeom"))
    spPr.insert(list(spPr).index(geom) + 1, blipfill)
    sh.name = "PERSON_SLASH"
    return sh


def add_pill(slide, x, y, w, h, text, fill=RED, color="FFFFFF", size=11):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.adjustments[0] = 0.5
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(fill)
    sh.line.fill.background()
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.name = "Microsoft YaHei"
    r.font.color.rgb = RGBColor.from_string(color)
    return sh


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    s = prs.slides.add_slide(prs.slide_layouts[6])

    # ① 白底
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = RGBColor(255, 255, 255)

    # ② 灰度淡底整图（左侧为主，透明度 80 = 不透明 20）
    from PIL import Image, ImageOps
    gray_path = os.path.join(ASSETS, "worker_gray.jpg")
    if not os.path.exists(gray_path):
        im = Image.open(os.path.join(ASSETS, FULL)).convert("L").convert("RGB")
        im.save(gray_path, quality=90)
    if os.path.exists(os.path.join(ASSETS, "gray_person.jpg")):
        gray_path = os.path.join(ASSETS, "gray_person.jpg")
        gray = s.shapes.add_picture(gray_path, Pt(430), Pt(60), Pt(260), Pt(460))
    else:
        gray = s.shapes.add_picture(gray_path, Pt(0), Pt(0), Pt(W), Pt(H))
    set_pic_alpha(gray, 22)
    gray.name = "BG_GRAY"

    # ③ 右侧彩色人物破格
    add_slash_person(s, os.path.join(ASSETS, PERSON))

    # ④ 红色书法大字
    add_text(s, 80, 82, 500, 110, "筑 城 念 家", 62, "STKaiti", RED, bold=True, name="TITLE")
    add_text(s, 88, 194, 400, 20, "每一颗匠心，都在为我们的家园添砖加瓦", 10,
             "Microsoft YaHei", "4A4A4A", name="SUBTITLE")

    # ⑤ 红色分隔线
    from pptx.enum.shapes import MSO_SHAPE as MS
    line = s.shapes.add_shape(MS.RECTANGLE, Pt(88), Pt(228), Pt(280), Pt(2))
    line.fill.solid(); line.fill.fore_color.rgb = RGBColor.from_string(RED)
    line.line.fill.background(); line.name = "DIVIDER"

    # ⑥ 正文
    body = ("建筑工地尘土飞扬，汗水顺着脸颊滑落。一身工装沾满污渍，\n"
            "红色安全帽下，劳动者手持电话，脸上是质朴温和的笑容。\n"
            "身在工地建设万家楼宇，心中牵挂远方家中亲人。一份辛劳，\n"
            "两份担当，一边筑造城市繁华，一边守护小家安稳，致敬每\n"
            "一位默默付出的建设者。")
    add_text(s, 88, 248, 460, 130, body, 11, "Microsoft YaHei", "333333", spacing=1.7, name="BODY")

    # ⑦ 两个红色胶囊
    add_pill(s, 88, 400, 160, 34, "汇报人：猫创")
    add_pill(s, 268, 400, 168, 34, "汇报时间：2026/08/22")

    dst = os.path.join(OUT, "E09.pptx")
    prs.save(dst)
    print("saved:", dst, "shapes =", len(s.shapes))


if __name__ == "__main__":
    build()
