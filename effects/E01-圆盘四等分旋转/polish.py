"""统一 8 页排版：标题/要点位置、字号、行距；并替换不符调的背景图。"""
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
import shutil

SRC = "D:/Workbuddy中国版工作路径/spaces/2026_11_23_15-54-09/projects/ppt_spin/圆盘旋转演示.pptx"
ASSETS = "D:/Workbuddy中国版工作路径/spaces/2026_11_23_15-54-09/projects/ppt_spin/assets"

p = Presentation(SRC)
for idx, s in enumerate(p.slides):
    for sh in s.shapes:
        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text.strip()
        if "●" in txt:
            sh.left = Pt(556)
            sh.top = Pt(430)
            sh.width = Pt(378)
            sh.height = Pt(100)
            tf = sh.text_frame
            tf.word_wrap = True
            for para in tf.paragraphs:
                para.line_spacing = 1.45
                para.space_after = Pt(6)
                para.alignment = PP_ALIGN.LEFT
                for r in para.runs:
                    r.font.size = Pt(11)
        elif txt and "PART" not in txt:
            sh.left = Pt(556)
            sh.top = Pt(296)
            sh.width = Pt(378)
            sh.height = Pt(110)
            tf = sh.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            for para in tf.paragraphs:
                para.line_spacing = 0.95
                para.alignment = PP_ALIGN.LEFT
                for r in para.runs:
                    r.font.size = Pt(31)
p.save(SRC)
print("layout polished")

# 替换第 5、6 页的抽象背景为风景图（保持整体调性一致）
p = Presentation(SRC)
swap = {4: "bg3.jpg", 5: "bg4.jpg"}
for idx, fname in swap.items():
    s = p.slides[idx]
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    for pic in pics:
        s.shapes._spTree.remove(pic._element)
    newpic = s.shapes.add_picture(f"{ASSETS}/{fname}", 0, 0,
                                  width=Pt(960), height=Pt(540))
    sp = newpic._element
    s.shapes._spTree.remove(sp)
    s.shapes._spTree.insert(2, sp)
    print(f"slide {idx+1} bg -> {fname}")
p.save(SRC)
print("saved")
