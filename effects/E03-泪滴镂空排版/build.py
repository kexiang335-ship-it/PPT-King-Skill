# -*- coding: utf-8 -*-
"""E03 泪滴镂空排版 · stage1 生成器

产出 E03_stage1.pptx（含 SUB_TRIM_1 底板 + SUB_TOOL_1_1..4 四个泪滴），
随后用 merge.ps1 做 COM 布尔剪除，再由 editor_sdk 加强调动画、tune_anim.py 改时长。

完整链路（三步，缺一步都不是成品）：
    1) python build.py                      -> E03_stage1.pptx
    2) powershell merge.ps1 -Pptx E03_stage1.pptx -OutPptx E03.pptx
    3) editor_sdk slide_add_anim 加 SCALE 强调动画 -> 保存为 E03_anim.pptx
    4) python tune_anim.py E03_anim.pptx E03_anim.pptx 10000 118000

素材默认取 ../../assets/bg1.jpg，可用环境变量 PPT_ASSETS 覆盖。

关键比例（不要随手改，这几个数是复刻能对上的原因）：
    - 卡片四边距 40pt，卡片 880x460（96% x 85% 画面）
    - 泪滴尺寸比 1.33：右下最大 176，右上/左下 132，左上 152
    - 四滴尖端统一朝中心：旋转 90 / 180 / 0 / 270
    - 卡片白 alpha 85%，外阴影 blur 10pt / dist 7pt / alpha 42%
"""
import os, sys
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

W, H = 960, 540
_HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else _HERE
ASSETS = os.environ.get("PPT_ASSETS", os.path.join(_HERE, "..", "..", "assets"))
BG = os.path.join(ASSETS, "bg1.jpg")

# ---- 参数（改这里即可换主题）----
CARD = (40, 40, 880, 460)               # x, y, w, h
CARD_ALPHA = 85                          # 不透明度 %
SHADOW = dict(blur=10, dist=7, alpha=42, dir=2700000)
HOLES = [                                # x, y, w, h, rot
    (452, 130, 152, 152, 90),            # 左上
    (626, 128, 132, 132, 180),           # 右上
    (448, 300, 132, 132, 0),             # 左下
    (612, 296, 176, 176, 270),           # 右下（更大，破对称）
]
TXT = dict(
    eyebrow=("Design Skills", 12, "Arial", (60, 60, 60)),
    title=("Gold Shore", 40, "Georgia", (30, 72, 52)),
    footer=("PRESENTER  2026.11.26", 8, "Arial", (110, 110, 110)),
)
BODY = ("A spring and summer season that still celebrates\n"
        "the soft wilderness and the long light. Golden\n"
        "hours and green shade, collected by the shore\n"
        "in a single, unhurried green.")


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


def set_shadow(sh, blur, dist, alpha, direction=2700000):
    """外阴影。注意：dist/dir 单位 EMU 与 1/60000 度，不是 pt / 度。"""
    spPr = sh._element.spPr
    eff = spPr.makeelement(qn("a:effectLst"), {})
    shdw = eff.makeelement(qn("a:outerShdw"), {
        "blurRad": str(int(blur * 12700)), "dist": str(int(dist * 12700)),
        "dir": str(direction), "algn": "ctr", "rotWithShape": "0"})
    clr = shdw.makeelement(qn("a:srgbClr"), {"val": "000000"})
    clr.append(clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 1000))}))
    shdw.append(clr); eff.append(shdw); spPr.append(eff)


def add_text(slide, x, y, w, h, text, size, font="Arial", color=RGBColor(0, 0, 0),
             bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             name=None, spacing=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    para = tf.paragraphs[0]
    para.alignment = align
    if spacing:
        para.line_spacing = spacing
    r = para.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = font
    r.font.color.rgb = color
    if name:
        tb.name = name
    return tb


def build():
    prs = Presentation()
    prs.slide_width = Pt(W)
    prs.slide_height = Pt(H)
    s = prs.slides.add_slide(prs.slide_layouts[6])

    s.shapes.add_picture(BG, Pt(0), Pt(0), Pt(W), Pt(H)).name = "BG_IMAGE"

    # 白色卡片 = 剪除底板（SUB_TRIM_1），一个底板配 4 个工具形
    cx, cy, cw, ch = CARD
    card = add_rect(s, cx, cy, cw, ch, RGBColor(255, 255, 255), CARD_ALPHA, "SUB_TRIM_1")
    set_shadow(card, SHADOW["blur"], SHADOW["dist"], SHADOW["alpha"], SHADOW["dir"])

    # 四个泪滴（SUB_TOOL_1_1..4）。默认尖端朝右上 45°，靠 rotation 转到位
    for i, (x, y, w, h, rot) in enumerate(HOLES):
        sh = s.shapes.add_shape(MSO_SHAPE.TEAR, Pt(x), Pt(y), Pt(w), Pt(h))
        sh.rotation = rot
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor(255, 255, 255)
        sh.line.fill.background()
        sh.name = f"SUB_TOOL_1_{i+1}"

    # 文案（全部左对齐，卡片左侧留白 48pt）
    t, sz, fn, col = TXT["eyebrow"]
    add_text(s, cx + 48, cy + 110, 300, 24, t, sz, fn, RGBColor(*col), name="EYEBROW")
    t, sz, fn, col = TXT["title"]
    add_text(s, cx + 46, cy + 140, 420, 60, t, sz, fn, RGBColor(*col), name="TITLE")
    add_text(s, cx + 48, cy + 218, 330, 120, BODY, 9, "Arial",
             RGBColor(70, 70, 70), align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, name="BODY", spacing=1.5)
    t, sz, fn, col = TXT["footer"]
    add_text(s, cx + 48, cy + 408, 300, 20, t, sz, fn, RGBColor(*col), name="FOOTER")

    dst = os.path.join(OUT, "E03_stage1.pptx")
    prs.save(dst)
    print("saved:", dst, "| shapes =", len(s.shapes))


if __name__ == "__main__":
    build()
