"""把 editor_sdk 生成的强调动画改成「自动播放 + 长时长 + 小幅放大」。

editor_sdk 的 slide_add_anim 不支持设置时长（固定 2000ms）与"与上一动画同时"，
只能事后改 XML。这是本卡必须记录的引擎外补丁。
"""
import sys, zipfile, shutil, os, re

SRC = sys.argv[1]
DST = sys.argv[2] if len(sys.argv) > 2 else SRC
DUR = sys.argv[3] if len(sys.argv) > 3 else "10000"
PCT = sys.argv[4] if len(sys.argv) > 4 else "118000"   # 放大到 118%


def patch(xml):
    n = 0
    # 1) 自动播放：clickPar/indefinite -> withGroup/0
    a = 'nodeType="clickPar"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
    b = 'nodeType="withGroup"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
    if a in xml:
        xml = xml.replace(a, b); n += 1
    # 2) 与上一动画同时
    if 'nodeType="clickEffect"' in xml:
        xml = xml.replace('nodeType="clickEffect"', 'nodeType="withEffect"'); n += 1
    # 3) 时长
    xml, k = re.subn(r'(<p:animScale><p:cBhvr><p:cTn id="\d+" dur=")\d+(")', rf'\g<1>{DUR}\g<2>', xml)
    n += k
    # 4) 放大比例
    xml, k = re.subn(r'(<p:by x=")\d+(" y=")\d+("/>)', rf'\g<1>{PCT}\g<2>{PCT}\g<3>', xml)
    n += k
    return xml, n


def main():
    tmp = DST + ".tmp"
    with zipfile.ZipFile(SRC) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if re.match(r"ppt/slides/slide\d+\.xml$", item.filename):
                s = data.decode("utf-8")
                if "<p:animScale>" in s:
                    s, n = patch(s)
                    print(f"{item.filename}: {n} patches")
                data = s.encode("utf-8")
            zo.writestr(item, data)
    shutil.move(tmp, DST)
    print("saved ->", DST)


if __name__ == "__main__":
    main()
