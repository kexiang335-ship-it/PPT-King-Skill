"""给指定形状加"直线"动画路径（motion path），并设为自动播放、可选同时。

editor_sdk 的 16 种动画（FADE/SCALE/APPEAR/DISAPPEAR/FLY/FLOAT/ROTATE/PLUS/SPREAD/
ENTER_ROTATE/ENTER_SCALE）里没有 motion path，只能手写 p:animMotion。

用法：
    python add_motion_path.py in.pptx out.pptx --shape BG_IMAGE --dx 0.0016 --dur 8000
dx 是相对幻灯片宽度的比例（0.0016 ≈ 1.5pt/960pt）。
"""
import sys, re, zipfile, shutil, os, argparse
from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
P = NS["p"]


def q(t):
    pre, local = t.split(":")
    return "{%s}%s" % (NS[pre], local)


def find_spid_by_name(tree, name):
    for sp in tree.iter(q("p:cNvPr")):
        if sp.get("name") == name:
            return sp.get("id")
    return None


def build_timing(spid, path, dur, delay):
    """构造最小可用的 p:timing 树：一个 motion path 效果。"""
    return f'''
<p:timing xmlns:p="{P}">
  <p:tnLst>
    <p:par>
      <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
        <p:childTnLst>
          <p:seq concurrent="1" nextAc="seek">
            <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
              <p:childTnLst>
                <p:par>
                  <p:cTn id="3" fill="hold">
                    <p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>
                    <p:childTnLst>
                      <p:par>
                        <p:cTn id="4" fill="hold">
                          <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                          <p:childTnLst>
                            <p:par>
                              <p:cTn id="5" presetID="0" presetClass="path" presetSubtype="0"
                                     fill="hold" nodeType="withEffect">
                                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                <p:childTnLst>
                                  <p:animMotion origin="layout" path="{path}"
                                                pathEditMode="relative" ptsTypes="AA">
                                    <p:cBhvr>
                                      <p:cTn id="6" dur="{dur}" fill="hold"/>
                                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                                      <p:attrNameLst>
                                        <p:attrName>ppt_x</p:attrName>
                                        <p:attrName>ppt_y</p:attrName>
                                      </p:attrNameLst>
                                    </p:cBhvr>
                                  </p:animMotion>
                                </p:childTnLst>
                              </p:cTn>
                            </p:par>
                          </p:childTnLst>
                        </p:cTn>
                      </p:par>
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
            <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
            <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
          </p:seq>
        </p:childTnLst>
      </p:cTn>
    </p:par>
  </p:tnLst>
</p:timing>'''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src"); ap.add_argument("dst")
    ap.add_argument("--shape", required=True, help="形状名，如 BG_IMAGE")
    ap.add_argument("--dx", type=float, default=0.0016, help="相对幻灯片宽的位移比例")
    ap.add_argument("--dy", type=float, default=0.0)
    ap.add_argument("--dur", type=int, default=8000)
    ap.add_argument("--delay", type=int, default=0)
    a = ap.parse_args()

    path = f"M 0 0 L {a.dx:.6f} {a.dy:.6f} "
    changed = 0
    tmp = a.dst + ".tmp"
    with zipfile.ZipFile(a.src) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if re.match(r"ppt/slides/slide\d+\.xml$", item.filename):
                root = etree.fromstring(data)
                spid = find_spid_by_name(root, a.shape)
                if spid is None:
                    print(f"{item.filename}: shape '{a.shape}' not found")
                else:
                    for old in root.findall(q("p:timing")):
                        root.remove(old)
                    root.append(etree.fromstring(build_timing(spid, path, a.dur, a.delay).strip()))
                    data = etree.tostring(root, xml_declaration=True,
                                          encoding="UTF-8", standalone=True)
                    changed += 1
                    print(f"{item.filename}: motion path on spid={spid} path={path.strip()} dur={a.dur}")
            zo.writestr(item, data)
    shutil.move(tmp, a.dst)
    print("slides patched =", changed, "->", a.dst)


if __name__ == "__main__":
    main()
