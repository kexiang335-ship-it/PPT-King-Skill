"""为指定 pptx 的每页写入「平滑(Morph)」切换。参数化版本。

用法：
    python add_morph.py <src.pptx> <dst.pptx> [duration_ms] [option]
    option: byObject | byWord | byChar
"""
import sys
from pptx import Presentation
from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def morph_xml(dur_ms=1200, option="byObject"):
    return f'''<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}">
  <mc:Choice Requires="p159" xmlns:p159="{NS_P159}">
    <p:transition xmlns:p14="{NS_P14}" spd="slow" p14:dur="{dur_ms}">
      <p159:morph option="{option}"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="slow"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>'''


def add_morph(src, dst, dur_ms=1200, option="byObject"):
    prs = Presentation(src)
    n = 0
    for i, slide in enumerate(prs.slides):
        sld = slide._element
        for old in sld.findall(f"{{{NS_P}}}transition"):
            sld.remove(old)
        for old in sld.findall(f"{{{NS_MC}}}AlternateContent"):
            sld.remove(old)
        el = etree.fromstring(morph_xml(dur_ms, option))
        anchor = sld.find(f"{{{NS_P}}}clrMapOvr")
        if anchor is not None:
            anchor.addnext(el)
        else:
            sld.append(el)
        n += 1
    prs.save(dst)
    print(f"morph written: {n} slides, dur={dur_ms}ms, option={option} -> {dst}")
    return n


if __name__ == "__main__":
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    dur = int(sys.argv[3]) if len(sys.argv) > 3 else 1200
    opt = sys.argv[4] if len(sys.argv) > 4 else "byObject"
    add_morph(src, dst, dur, opt)
