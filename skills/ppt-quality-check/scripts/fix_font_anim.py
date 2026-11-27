# -*- coding: utf-8 -*-
"""字体统一 + Morph 切换 + 背景慢放大 —— 交付前"最后一刀"。

抽自 projects/orderA_v2_effectlib_20261127/tools/polish_font_anim.py（2026-11-27 实测定稿）。
引擎（editor_sdk）做不到的三件事，这里一次补齐：
  1. 字体三写（a:latin / a:ea / a:cs），中文才真正生效
  2. 每页 Morph 1.2s 转场（新建页默认 EntryEffect=0）
  3. 满版背景 10s / 118% 推近，并改成进页自动播放

用法：
  python fix_font_anim.py <src.pptx> <dst.pptx> \
      --title-font "HarmonyOS Sans SC Bold" --body-font "HarmonyOS Sans SC" \
      --bg-name BG_IMAGE --kenburns 10000 118000 [--no-morph] [--no-kenburns]

注意：形状名（BG_IMAGE / TITLE* / NUM_*）是本团制作约定；换名请改 is_title_shape / bg-name。
改完必须跑 font_anim_audit.py 复核。
"""
import sys, argparse
from pptx import Presentation
from pptx.oxml.ns import qn
from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"   # 2015/09，不是 2010/01
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

TITLE_PREFIX = ("TITLE", "EYEBROW_TITLE")
NUMBER_PREFIX = ("NUM_", "BIGNUM", "STAT")


def retype_run(r, face):
    """一个 run 同时写 latin + ea + cs，缺任一项中文就可能回落。"""
    rPr = r._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = etree.SubElement(rPr, qn(tag))
        e.set("typeface", face)


def add_morph(sld, dur=1200):
    for old in sld.findall("{%s}transition" % NS_P):
        sld.remove(old)
    for alt in sld.findall("{%s}AlternateContent" % NS_MC):
        sld.remove(alt)
    xml = (
        '<mc:AlternateContent xmlns:mc="%s" xmlns:p="%s">'
        '<mc:Choice Requires="p159" xmlns:p159="%s">'
        '<p:transition xmlns:p14="%s" spd="slow" p14:dur="%d">'
        '<p159:morph option="byObject"/></p:transition></mc:Choice>'
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>'
        "</mc:AlternateContent>" % (NS_MC, NS_P, NS_P159, NS_P14, dur)
    )
    el = etree.fromstring(xml)
    anchor = sld.find("{%s}clrMapOvr" % NS_P)
    if anchor is not None:
        anchor.addnext(el)
    else:
        sld.append(el)


def make_ken_burns(sld, shape_id, dur_ms=10000, scale=118000):
    """满版背景推近。nodeType=withEffect 不排队；delay=indefinite 必须改 0 才会自动播。"""
    spid = str(shape_id)
    timing = sld.find("{%s}timing" % NS_P)
    if timing is None:
        timing = etree.SubElement(sld, "{%s}timing" % NS_P)
    xml = (
        '<p:tnLst xmlns:p="%s" xmlns:a="%s">'
        '<p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        "<p:childTnLst><p:par><p:cTn id=\"3\" fill=\"hold\">"
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
        '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:animScale presetID="1" presetClass="emph" presetSubtype="0" accel="0" decel="0" '
        'autoRev="0" nodeType="withEffect"><p:cBhvr>'
        '<p:cTn id="5" dur="%d" fill="hold"/>'
        '<p:tgtEl><p:spTgt spid="%s"/></p:tgtEl>'
        "<p:attrNameLst><p:attrName>style.scale</p:attrName></p:attrNameLst></p:cBhvr>"
        '<p:by x="%d" y="%d"/></p:animScale>'
        "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        "</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>"
        % (NS_P, NS_A, dur_ms, spid, scale, scale)
    )
    node = etree.fromstring(xml)
    for st in node.iter("{%s}stCondLst" % NS_P):
        for c in st.findall("{%s}cond" % NS_P):
            if c.get("delay") == "indefinite":
                c.set("delay", "0")       # 进页即播
    timing.append(node)


def is_title_shape(sh):
    return sh.name.startswith(TITLE_PREFIX)


def is_number_shape(sh):
    return sh.name.startswith(NUMBER_PREFIX)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--title-font", default="HarmonyOS Sans SC Bold")
    ap.add_argument("--body-font", default="HarmonyOS Sans SC")
    ap.add_argument("--title-min-pt", type=float, default=26.0,
                    help="字号 >= 该值视为标题（另有形状名判定）")
    ap.add_argument("--bg-name", default="BG_IMAGE")
    ap.add_argument("--kenburns", nargs=2, type=int, default=[10000, 118000],
                    metavar=("DUR_MS", "SCALE_PERMILLE"))
    ap.add_argument("--no-morph", action="store_true")
    ap.add_argument("--no-kenburns", action="store_true")
    a = ap.parse_args()

    prs = Presentation(a.src)
    print("slides:", len(prs.slides._sldIdLst))
    for i, slide in enumerate(prs.slides, 1):
        sld = slide._element
        n_title = n_body = 0
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    if not r.text.strip():
                        continue
                    big = (
                        (r.font.size is not None and r.font.size.pt >= a.title_min_pt)
                        or is_title_shape(sh) or is_number_shape(sh)
                    )
                    retype_run(r, a.title_font if big else a.body_font)
                    if big:
                        n_title += 1
                    else:
                        n_body += 1

        if not a.no_morph:
            add_morph(sld, 1200)

        kb = False
        if not a.no_kenburns:
            bg = next((s for s in slide.shapes if s.name == a.bg_name), None)
            if bg is not None:
                make_ken_burns(sld, bg.shape_id, a.kenburns[0], a.kenburns[1])
                kb = True
        print(f"  p{i}: title_runs={n_title} body_runs={n_body} morph={not a.no_morph} kenburns={kb}")

    prs.save(a.dst)
    print("saved:", a.dst)
    print("下一步：python font_anim_audit.py \"" + a.dst + "\"")


if __name__ == "__main__":
    sys.exit(main())
