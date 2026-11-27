# -*- coding: utf-8 -*-
"""day1 效果卡共用底层：全部产出 PPT 原生对象（python-pptx / a:custGeom / COM）。
禁止 AI 生图、禁止 SVG 编译、禁止整页贴图。
"""
import os, math, glob, subprocess
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image, ImageDraw

W, H = 960, 540
PT = 12700
EFFECTS = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.abspath(os.path.join(EFFECTS, "..", "assets"))
TEMP = "D:/temp/pptlearn"

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def text(slide, x, y, w, h, s, size=18, color="FFFFFF", bold=False,
         font="Microsoft YaHei", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         name=None, spacing=None, italic=False):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = True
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
    r.font.italic = italic
    r.font.name = font
    r.font.color.rgb = RGBColor.from_string(color)
    if name:
        tb.name = name
    return tb


def rect(slide, x, y, w, h, fill=None, line=None, radius=False, alpha=None, name=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
                                 Pt(x), Pt(y), Pt(w), Pt(h))
    if radius:
        try:
            shp.adjustments[0] = 0.18
        except Exception:
            pass
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill)
        if alpha is not None:
            set_alpha(shp.fill.fore_color._xFill, alpha)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = RGBColor.from_string(line)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def ellipse(slide, x, y, w, h, fill=None, line=None, name=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Pt(x), Pt(y), Pt(w), Pt(h))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = RGBColor.from_string(line)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def polygon(slide, pts, fill, line=None, alpha=None, name=None):
    """自由多边形 -> a:custGeom。pts 为 [(x,y),...] px@96dpi。"""
    fb = slide.shapes.build_freeform(Emu(int(pts[0][0] * PT)), Emu(int(pts[0][1] * PT)), scale=1.0)
    fb.add_line_segments([(Emu(int(x * PT)), Emu(int(y * PT))) for x, y in pts[1:]], close=True)
    shp = fb.convert_to_shape()
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor.from_string(fill)
    if alpha is not None:
        set_alpha(shp.fill.fore_color._xFill, alpha)
    if line:
        shp.line.color.rgb = RGBColor.from_string(line)
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def set_alpha(xFill, pct):
    """pct: 0=全透明, 100=不透明。"""
    srgb = xFill.find(qn("a:srgbClr"))
    if srgb is None:
        return
    for old in srgb.findall(qn("a:alpha")):
        srgb.remove(old)
    a = etree.SubElement(srgb, qn("a:alpha"))
    a.set("val", str(int(pct * 1000)))


def gradient(shape, stops, angle=0):
    """stops: [(pos0to100000, 'RRGGBB', opacity0to100), ...]；angle 度，0=左到右。"""
    spPr = shape._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    gf = etree.Element(qn("a:gradFill"))
    gf.set("flip", "none")
    gf.set("rotWithShape", "1")
    gsl = etree.SubElement(gf, qn("a:gsLst"))
    for pos, color, opacity in stops:
        gs = etree.SubElement(gsl, qn("a:gs"))
        gs.set("pos", str(int(pos)))
        sr = etree.SubElement(gs, qn("a:srgbClr"))
        sr.set("val", color)
        if opacity < 100:
            al = etree.SubElement(sr, qn("a:alpha"))
            al.set("val", str(int(opacity * 1000)))
    lin = etree.SubElement(gf, qn("a:lin"))
    lin.set("ang", str(int(angle * 60000)))
    lin.set("scaled", "0")
    # 必须落在几何之后、a:ln 之前，否则 PowerPoint 判为非法顺序而丢填充
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addprevious(gf)
    else:
        spPr.append(gf)


def shadow(shape, blur=20, dist=6, direction=5400000, opacity=30):
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    sh.set("blurRad", str(int(blur * PT)))
    sh.set("dist", str(int(dist * PT)))
    sh.set("dir", str(int(direction)))
    sh.set("algn", "ctr")
    sh.set("rotWithShape", "0")
    sr = etree.SubElement(sh, qn("a:srgbClr"))
    sr.set("val", "000000")
    al = etree.SubElement(sr, qn("a:alpha"))
    al.set("val", str(int(opacity * 1000)))


def picture(slide, path, x=0, y=0, w=W, h=H, name=None):
    shp = slide.shapes.add_picture(path, Pt(x), Pt(y), Pt(w), Pt(h))
    if name:
        shp.name = name
    return shp


def morph(prs, dur=1400, option="byObject"):
    xml = f'''<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}">
  <mc:Choice Requires="p159" xmlns:p159="{NS_P159}">
    <p:transition xmlns:p14="{NS_P14}" spd="slow" p14:dur="{dur}">
      <p159:morph option="{option}"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
</mc:AlternateContent>'''
    for slide in prs.slides:
        sld = slide._element
        for old in sld.findall(qn("p:transition")):
            sld.remove(old)
        for old in sld.findall("{%s}AlternateContent" % NS_MC):
            sld.remove(old)
        el = etree.fromstring(xml)
        anchor = sld.find(qn("p:clrMapOvr"))
        if anchor is not None:
            anchor.addnext(el)
        else:
            sld.append(el)


def export_png(pptx, outdir, width=1600, height=900):
    """PowerPoint COM 逐页导出；失败重试 4 次。"""
    import win32com.client
    import time
    os.makedirs(outdir, exist_ok=True)
    last = None
    for attempt in range(4):
        app = None
        try:
            subprocess.run(["taskkill", "/F", "/IM", "POWERPNT.EXE"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            time.sleep(0.6)
            app = win32com.client.Dispatch("PowerPoint.Application")
            pres = app.Presentations.Open(os.path.abspath(pptx), True, False, False)
            for i in range(1, pres.Slides.Count + 1):
                pres.Slides.Item(i).Export(os.path.join(outdir, "p%02d.png" % i), "PNG", width, height)
            n = pres.Slides.Count
            pres.Close()
            app.Quit()
            return n
        except Exception as e:
            last = e
            if app:
                try:
                    app.Quit()
                except Exception:
                    pass
            time.sleep(1.5)
    raise RuntimeError("COM export failed: %s" % last)


def contact_sheet(images, out, cols=4, tw=400, th=225):
    rows = math.ceil(len(images) / cols)
    sheet = Image.new("RGB", (cols * tw, rows * th), (245, 245, 245))
    d = ImageDraw.Draw(sheet)
    for i, fp in enumerate(images):
        im = Image.open(fp).convert("RGB")
        im.thumbnail((tw, th))
        x, y = (i % cols) * tw, (i // cols) * th
        sheet.paste(im, (x, y))
        d.rectangle((x, y, x + 18, y + 15), fill=(0, 0, 0))
        d.text((x + 3, y + 1), str(i + 1), fill=(255, 255, 255))
    sheet.save(out, "JPEG", quality=85)


def ref_final(vid, out, frame=None):
    """从教程成品帧生成比对基准（教程帧，不是我的产出）。"""
    files = sorted(glob.glob(os.path.join(TEMP, "cat_frames", vid, "f*.jpg")))
    fp = files[-1] if frame is None else files[frame - 1]
    im = Image.open(fp).convert("RGB")
    im = im.resize((960, 540), Image.LANCZOS)
    im.save(out, "JPEG", quality=88)
    return fp


def save_card(out_dir, prs, params, fingerprint, card_md, compare_dir=None):
    os.makedirs(out_dir, exist_ok=True)
    import json
    prs.save(os.path.join(out_dir, "template.pptx"))
    with open(os.path.join(out_dir, "params.json"), "w", encoding="utf-8") as f:
        json.dump(params, f, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "fingerprint.json"), "w", encoding="utf-8") as f:
        json.dump(fingerprint, f, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(card_md)
    if compare_dir:
        pngs = sorted(glob.glob(os.path.join(compare_dir, "p*.png")))
        if pngs:
            contact_sheet(pngs, os.path.join(out_dir, "preview.jpg"))
