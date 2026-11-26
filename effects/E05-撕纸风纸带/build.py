# -*- coding: utf-8 -*-
"""E05 撕纸风排版

教程原动作（@猫创PPT 26.9s）：
  插入图片 -> 加入撕纸素材 -> 插入形状-任意多边形，沿撕纸边缘绘制闭合
  -> 填充颜色、透明度 10、无线条 -> 素材置于顶层 -> 加文案

editor_sdk 无「任意多边形」工具（80 个 slide_* 里只有 slide_add_shape 的预设形状），
本卡用 python-pptx 的 build_freeform() 生成真正的 a:custGeom 自由多边形，
在 PowerPoint 里是可用「编辑顶点」继续调的原生形状，不是图片。

构图（量自参考帧）：不是"底部纸面"，是一条**上下两边都撕裂、横贯左侧的纸带**，
右端留一卷未展开的纸卷。

用法：python build.py [out_dir]
首次运行若缺 assets/torn_top.png / torn_bottom.png 会自动用 PIL 合成。
"""
import os, sys, random, math
from lxml import etree
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn, nsdecls

W, H = 960, 540
PT = 12700
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

# ---- 参数 ----
BG = "bg6.jpg"
CREAM = "EDE3D0"
CREAM_ALPHA = 100
PAPER_R = 560                                   # 纸带右端 x（被纸卷挡住）
TOP = dict(y0=66, y1=137, amp=5.0, seed=11)     # 上撕口：左低右高
BOT = dict(y0=440, y1=414, amp=4.2, seed=23)    # 下撕口：左低右高（略缓）


def tear_y(t, x_right=PAPER_R, y0=0, y1=0, amp=0, seed=0):
    """连续撕口函数。t∈[0,1] 映射到 0..x_right。PNG 与多边形共用同一函数即可对齐。"""
    rnd = random.Random(seed)
    k = [rnd.uniform(1.2, 2.4), rnd.uniform(3.5, 6.0), rnd.uniform(9.0, 13.0)]
    ph = [rnd.uniform(0, 2 * math.pi) for _ in range(3)]
    w = [0.52, 0.30, 0.12]
    v = sum(w[j] * math.sin(2 * math.pi * k[j] * t + ph[j]) for j in range(3))
    v += 0.10 * math.sin(2 * math.pi * 47 * t + ph[0])
    return y0 + (y1 - y0) * t + v * amp


def make_torn_png(path, cfg, upward=True, depth=46, ss=3):
    """合成一条撕口素材：撕口外侧透明、内侧米白，交界有厚度暗边 + 稀疏纤维。

    upward=True 用于上撕口（纸在下方，向上撕）；False 用于下撕口（纸在上方）。
    """
    from PIL import Image, ImageDraw
    Wp, Hp = int(W * ss), int(H * ss)
    n = 1000
    pts = [tear_y(i / n, PAPER_R, **cfg) * ss for i in range(n + 1)]
    edge = [(i / n * PAPER_R * ss, pts[i]) for i in range(n + 1)]
    # 上撕口：纸在下方（往下填）；下撕口：纸在上方（往上填）
    sign = 1 if upward else -1

    img = Image.new("RGBA", (Wp, Hp), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # 只画"撕口 + 深 depth 的一条窄带"，纸面主体由下面的自由多边形负责。
    # 若画成半平面，两条带的并集会把整个画布铺满，背景照片就全被盖住了。
    off = [(x, y + sign * depth * ss) for x, y in edge]
    d.polygon(edge + list(reversed(off)), fill=(237, 227, 208, 255))
    d.line([(x, y + sign * 1.6 * ss) for x, y in edge], fill=(203, 191, 168, 235),
           width=max(1, int(2.2 * ss)), joint="curve")
    rnd = random.Random(cfg["seed"] + 99)
    for i in range(0, n, 23):
        x, y = edge[i]
        L = rnd.uniform(1.5, 4.0) * ss * sign
        d.line([(x, y), (x + rnd.uniform(-1.2, 1.2) * ss, y + L)],
               fill=(237, 227, 208, 190), width=max(1, int(0.6 * ss)))
    img = img.resize((int(W * 2), int(H * 2)), Image.LANCZOS)
    img.save(path)
    return path


def add_text(slide, x, y, w, h, s, size, font="思源宋体 CN Medium", color="FFFFFF",
             bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name=None,
             spacing=None):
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


def set_fill(sh, xml):
    """替换填充。注意：自由多边形的几何元素是 a:custGeom，不是 a:prstGeom。"""
    spPr = sh._element.spPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    anchor = spPr.find(qn("a:prstGeom")) if spPr.find(qn("a:prstGeom")) is not None \
        else spPr.find(qn("a:custGeom"))
    spPr.insert(list(spPr).index(anchor) + 1, etree.fromstring(xml))


def freeform(slide, pts_pt, fill=CREAM, alpha=CREAM_ALPHA, name="PAPER_FREEFORM"):
    ffb = slide.shapes.build_freeform(Emu(int(pts_pt[0][0] * PT)),
                                      Emu(int(pts_pt[0][1] * PT)), scale=1.0)
    ffb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts_pt[1:]],
                          close=True)
    sh = ffb.convert_to_shape()
    set_fill(sh, f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{fill}">'
                 f'<a:alpha val="{int(alpha*1000)}"/></a:srgbClr></a:solidFill>')
    sh.line.fill.background()
    sh.name = name
    return sh


def build():
    os.makedirs(ASSETS, exist_ok=True)
    top_png = os.path.join(ASSETS, "torn_top.png")
    bot_png = os.path.join(ASSETS, "torn_bottom.png")
    if not os.path.exists(top_png):
        make_torn_png(top_png, TOP, upward=True)
        print("synthesised:", top_png)
    if not os.path.exists(bot_png):
        make_torn_png(bot_png, BOT, upward=False)
        print("synthesised:", bot_png)

    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    s = prs.slides.add_slide(prs.slide_layouts[6])

    s.shapes.add_picture(os.path.join(ASSETS, BG), Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"

    # ① 纸带本体：上撕口 -> 右端直边 -> 下撕口 -> 左边缘，闭合
    xs = list(range(0, PAPER_R + 1, 8))
    top = [(x, tear_y(x / PAPER_R, PAPER_R, **TOP)) for x in xs]
    bot = [(x, tear_y(x / PAPER_R, PAPER_R, **BOT)) for x in reversed(xs)]
    freeform(s, top + [(PAPER_R, bot[0][1])] + bot)

    # ② 两条撕纸素材置顶（补纤维与厚度）
    s.shapes.add_picture(top_png, Pt(0), Pt(0), Pt(W), Pt(H)).name = "TORN_TOP"
    s.shapes.add_picture(bot_png, Pt(0), Pt(0), Pt(W), Pt(H)).name = "TORN_BOTTOM"

    # ③ 右端纸卷：圆柱明暗 + 左缘投影（教程此处用现成素材，这里用渐变等效）
    roll = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(556), Pt(158), Pt(126), Pt(330))
    roll.adjustments[0] = 0.16
    roll.line.fill.background()
    roll.rotation = 2
    roll.name = "PAPER_ROLL"
    set_fill(roll, f'<a:gradFill {nsdecls("a")} rotWithShape="1"><a:gsLst>'
                   '<a:gs pos="0"><a:srgbClr val="B7A98D"/></a:gs>'
                   '<a:gs pos="14000"><a:srgbClr val="FBF5E9"/></a:gs>'
                   '<a:gs pos="38000"><a:srgbClr val="FFFFFF"/></a:gs>'
                   '<a:gs pos="66000"><a:srgbClr val="F3EADA"/></a:gs>'
                   '<a:gs pos="88000"><a:srgbClr val="C6B79A"/></a:gs>'
                   '<a:gs pos="100000"><a:srgbClr val="EFE6D4"/></a:gs>'
                   '</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>')
    # 投影
    spPr = roll._element.spPr
    eff = etree.fromstring(
        f'<a:effectLst {nsdecls("a")}><a:outerShdw blurRad="{int(14*PT)}" '
        f'dist="{int(9*PT)}" dir="16200000" algn="ctr" rotWithShape="0">'
        '<a:srgbClr val="000000"><a:alpha val="46000"/></a:srgbClr>'
        '</a:outerShdw></a:effectLst>')
    spPr.append(eff)

    # ④ 文案：暖黑大字 + 朱印 + 两行小字
    add_text(s, 60, 168, 420, 140, "云亭归鹤", 92, "思源宋体 CN Bold",
             "1F2A24", name="TITLE")
    seal = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(486), Pt(182), Pt(30), Pt(40))
    set_fill(seal, f'<a:solidFill {nsdecls("a")}><a:srgbClr val="9C2B22"/></a:solidFill>')
    seal.line.fill.background()
    seal.name = "SEAL"
    add_text(s, 486, 192, 30, 22, "云亭", 7, "思源宋体 CN Bold", "F2E9DA",
             align=PP_ALIGN.CENTER, name="SEAL_TEXT")
    add_text(s, 96, 330, 370, 40,
             "云亭归鹤，古苑风清。檐角轻拂云影，鹤群掠过长空，\n"
             "一树浅花静绽，把岁月的温柔都揉进了这幅古意里。",
             7.5, "思源宋体 CN Normal", "3C4A42", spacing=1.8, name="BODY")

    dst = os.path.join(OUT, "E05.pptx")
    prs.save(dst)
    print("saved:", dst, "shapes =", len(s.shapes))


if __name__ == "__main__":
    build()
