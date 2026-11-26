"""为每一页写入 PowerPoint 2019+ 的「平滑(Morph)」切换效果。"""
from pptx import Presentation
from lxml import etree
import sys

SRC = "D:/Workbuddy中国版工作路径/spaces/2026_11_23_15-54-09/projects/ppt_spin/圆盘旋转演示.pptx"
DST = "D:/Workbuddy中国版工作路径/spaces/2026_11_23_15-54-09/projects/ppt_spin/圆盘旋转演示_带平滑切换.pptx"

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

MORPH_XML = f'''<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}">
  <mc:Choice Requires="p159" xmlns:p159="{NS_P159}">
    <p:transition xmlns:p14="{NS_P14}" spd="slow" p14:dur="1200">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>'''

prs = Presentation(SRC)
for i, slide in enumerate(prs.slides):
    sld = slide._element
    # 移除旧的 transition
    for old in sld.findall(f"{{{NS_P}}}transition"):
        sld.remove(old)
    for old in sld.findall(f"{{{NS_MC}}}AlternateContent"):
        sld.remove(old)
    el = etree.fromstring(MORPH_XML)
    # 顺序: cSld, clrMapOvr, transition, timing, extLst
    anchor = sld.find(f"{{{NS_P}}}clrMapOvr")
    if anchor is not None:
        anchor.addnext(el)
    else:
        sld.append(el)
    print(f"slide {i+1}: morph written")

prs.save(DST)
print("saved ->", DST)
