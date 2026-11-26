# -*- coding: utf-8 -*-
"""E10 · 鲜花 3D 花环（三层亮度错位）

教程：@猫创PPT · 44s · 7.8w 赞
旁白：「复制多几个摆在四周，全选右键剪切粘贴为图片格式，拉大亮度调整为-40。
复制花环亮度-20，拉大旋转做出层次感，再复制亮度0，旋转调整位置和大小。
加入标题文字，复制这一页去掉标题加入目录，依次对每个花环角度调整，最后给第二页添加金边。」

核心：4 角鲜花 × 3 层亮度（暗/中/亮）× 不同旋转角度 = 立体花环。

用法：python build.py .
"""
import os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

W, H = 960, 540
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))

CORNERS = ["tl", "tr", "bl", "br"]
# 三个亮度层：暗(-40) / 中(-20) / 亮(0)，各层缩放与旋转
LAYERS = [
    dict(suffix="d", scale=1.10, rot=[8, -8, -8, 8]),     # 底层暗，最大
    dict(suffix="m", scale=1.00, rot=[-6, 6, 6, -6]),     # 中层
    dict(suffix="l", scale=0.90, rot=[4, -4, -4, 4]),     # 顶层亮，最小
]


def add_text(slide, x, y, w, h, s, size, font="Microsoft YaHei", color="4A2A5A",
             bold=False, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name=None, spacing=None):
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


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)

    # 位置：每角花的基准框
    boxes = {
        "tl": (0, 0, 360, 230),
        "tr": (600, 0, 360, 230),
        "bl": (0, 310, 360, 230),
        "br": (600, 310, 360, 230),
    }

    for page in range(2):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = RGBColor(255, 255, 255)

        for L in LAYERS:
            for i, corner in enumerate(CORNERS):
                path = os.path.join(ASSETS, f"flower_{corner}_{L['suffix']}.png")
                if not os.path.exists(path):
                    continue
                bx, by, bw, bh = boxes[corner]
                sc = L["scale"]
                nw, nh = bw * sc, bh * sc
                nx = bx - (nw - bw) / 2
                ny = by - (nh - bh) / 2
                sh = s.shapes.add_picture(path, Pt(nx), Pt(ny), Pt(nw), Pt(nh))
                # 第 2 页角度微调（教程：依次调整每个花环角度）
                sh.rotation = L["rot"][i] + (page * (i + 1) * 4)
                sh.name = f"FLOWER_{corner}_{L['suffix']}"

        if page == 0:
            add_text(s, 230, 212, 500, 60, "花下遇倾心", 38, "STKaiti", "7A3B8C", name="TITLE")
            add_text(s, 200, 330, 560, 90,
                     "紫花轻落满枝新，缓步花间遇故人。\n"
                     "一眼春风藏心事，此生恰好动倾心。",
                     15, "SimSun", "2A2A2A", spacing=1.9, name="BODY")
        else:
            add_text(s, 230, 212, 500, 60, "目  录", 38, "STKaiti", "7A3B8C", name="TITLE")
            add_text(s, 200, 300, 560, 140,
                     "01  春日序曲        02  花间漫步\n"
                     "03  光影留痕        04  心事寄花",
                     14, "SimSun", "2A2A2A", spacing=2.0, name="MENU")

    dst = os.path.join(OUT, "E10.pptx")
    prs.save(dst)
    print("saved:", dst, "slides =", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    build()
