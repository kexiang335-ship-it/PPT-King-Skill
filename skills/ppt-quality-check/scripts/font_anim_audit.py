# -*- coding: utf-8 -*-
"""字体与动效专项审计 —— 交付前必跑。

检查四件事：
  1. 字体三写（a:latin / a:ea / a:cs）是否齐全，中文是否会回落
  2. 字体名是否落在白名单（拦 STSong 冒充华文中宋这类错）
  3. 每页是否有转场（新建页默认 EntryEffect=0 = 硬切）
  4. 动画是否会自动播放（p:cond@delay="indefinite" = 要点击才播）

用法：
  python font_anim_audit.py <file.pptx> [--json out.json]
退出码：0 通过；1 有 error。
"""
import sys, json, re, zipfile, argparse
from collections import Counter, OrderedDict

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
}
P = "{%s}" % NS["p"]
A = "{%s}" % NS["a"]

# 本机实测可用的中英文字体（docs/07 白名单）。不在此列的只 warn，不 block。
WHITELIST = {
    "HarmonyOS Sans SC", "HarmonyOS Sans SC Medium", "HarmonyOS Sans SC Bold",
    "Noto Sans SC", "Noto Sans SC Medium", "Noto Sans SC Bold",
    "Noto Serif SC", "STZhongsong", "STSong", "SimSun", "SimHei", "KaiTi",
    "FangSong", "Microsoft YaHei", "Microsoft YaHei Light", "DengXian", "微软雅黑",
    "微软雅黑 Light", "黑体", "宋体", "楷体", "仿宋", "等线",
    "华文行楷", "华文新魏", "华文隶书", "华文琥珀", "华文彩云", "华文细黑",
}
# 已知高危：写错会毁版式
RISKY = {
    "STSong": "华文宋体（细宋）。想要华文中宋请写 STZhongsong",
    "Source Han Serif SC Heavy": "当前用户安装，换机易掉字，改用 Noto Serif SC",
}
PLACEHOLDER = {"", "+mn-lt", "+mn-ea", "+mn-cs", "等线"}


def slide_xmls(z):
    names = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
    names.sort(key=lambda n: int(re.search(r"(\d+)\.xml$", n).group(1)))
    return names


def audit(path):
    report = {"file": path, "slides": [], "errors": [], "warnings": []}
    faces = Counter()
    with zipfile.ZipFile(path) as z:
        for name in slide_xmls(z):
            import xml.etree.ElementTree as ET
            root = ET.fromstring(z.read(name))
            idx = int(re.search(r"(\d+)\.xml$", name).group(1))
            item = OrderedDict(slide=idx, fonts=[], missing=[], transition=None,
                               transition_dur=None, anims=0, autoplay=0, click_wait=0,
                               scale_anims=[])

            # ---- 字体 ----
            for r in root.iter(A + "r"):
                rPr = r.find(A + "rPr")
                t = r.find(A + "t")
                text = (t.text or "") if t is not None else ""
                if not text.strip():
                    continue
                got = {}
                for tag in ("latin", "ea", "cs"):
                    e = rPr.find(A + tag) if rPr is not None else None
                    got[tag] = e.get("typeface") if e is not None else None
                if not got["latin"] and not got["ea"]:
                    item["missing"].append(text[:16])
                    continue
                for v in got.values():
                    if v:
                        faces[v] += 1
                item["fonts"].append({"text": text[:16], **got})

            # ---- 转场 ----
            tr = root.find(P + "transition")
            if tr is None:
                for alt in root.iter("{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"):
                    tr = alt.find(".//" + P + "transition")
                    if tr is not None:
                        break
            if tr is not None:
                morph = tr.find(".//{%s}morph" % NS["p159"])
                if morph is None:
                    morph = tr.find(".//{http://schemas.microsoft.com/office/powerpoint/2010/main}morph")
                item["transition"] = "morph" if morph is not None else "other"
                item["transition_dur"] = int(float(tr.get("{%s}dur" % NS["p14"], 0) or 0)) or None

            # ---- 动画 ----
            timing = root.find(P + "timing")
            if timing is not None:
                for cn in timing.iter(P + "cTn"):
                    if cn.get("nodeType") in ("tmRoot", "mainSeq"):
                        continue
                    d = cn.get("dur")
                    if d and d.isdigit() and int(d) > 100:
                        item["anims"] += 1
                for cond in timing.iter(P + "cond"):
                    if cond.get("delay") == "indefinite":
                        item["click_wait"] += 1
                    elif cond.get("delay") == "0":
                        item["autoplay"] += 1
                for sc in timing.iter(P + "animScale"):
                    by = sc.find(P + "by")
                    dur = sc.find(".//" + P + "cTn")
                    item["scale_anims"].append({
                        "by": [by.get("x"), by.get("y")] if by is not None else None,
                        "dur": dur.get("dur") if dur is not None else None,
                        "nodeType": sc.get("nodeType"),
                    })

            # ---- 判定 ----
            if item["missing"]:
                report["errors"].append(
                    f"P{idx}: {len(item['missing'])} 个 run 没有字体（中文会回落主题字体），例：{item['missing'][:3]}")
            if item["transition"] is None:
                report["errors"].append(f"P{idx}: 没有转场（EntryEffect=0，翻页是硬切）")
            elif item["transition"] == "other":
                report["warnings"].append(f"P{idx}: 转场不是 morph")
            if item["anims"] == 0 and item["transition"] is None:
                report["warnings"].append(f"P{idx}: 既无转场也无对象动画（整页静止）")
            if item["click_wait"] > 0:
                report["warnings"].append(
                    f"P{idx}: {item['click_wait']} 处 delay=indefinite（放映时要点击才播）")
            for sa in item["scale_anims"]:
                if sa["nodeType"] != "withEffect":
                    report["warnings"].append(f"P{idx}: animScale nodeType={sa['nodeType']}（建议 withEffect）")
                if sa["by"] and sa["by"][0] and int(sa["by"][0]) > 130000:
                    report["warnings"].append(f"P{idx}: 缩放 {int(sa['by'][0])/1000}% 过猛（建议 118%）")

            report["slides"].append(item)

    # ---- 字体名判定 ----
    report["font_faces"] = dict(faces)
    for face, n in faces.items():
        if face in PLACEHOLDER:
            report["errors"].append(f"字体 '{face}' 是占位/主题字体，等于没选（{n} 个 run）")
        elif face in RISKY:
            report["errors"].append(f"字体 '{face}' 高危：{RISKY[face]}（{n} 个 run）")
        elif face not in WHITELIST:
            report["warnings"].append(f"字体 '{face}' 不在白名单，确认本机已装（{n} 个 run）")
    if len({f for f in faces if not f.startswith("+")}) == 1 and sum(faces.values()) > 20:
        report["warnings"].append("全稿只有一个字体族，检查是否漏了标题字体（'没想过字体'信号）")

    # ---- 总判定 ----
    err = len(report["errors"]); warn = len(report["warnings"])
    report["ok"] = err == 0
    report["summary"] = f"{'PASS' if err == 0 else 'FAIL'}  error={err} warn={warn} slides={len(report['slides'])}"
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--json")
    a = ap.parse_args()
    rep = audit(a.pptx)
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(rep, f, ensure_ascii=False, indent=2)
    print(rep["summary"])
    for s in rep["slides"]:
        print(f"  P{s['slide']}: fonts={len(s['fonts'])} missing={len(s['missing'])} "
              f"transition={s['transition']}({s['transition_dur']}ms) "
              f"anims={s['anims']} clickWait={s['click_wait']}")
    for e in rep["errors"]:
        print("  [ERROR]", e)
    for w in rep["warnings"]:
        print("  [WARN ]", w)
    print("字体清单：", rep["font_faces"])
    sys.exit(0 if rep["ok"] else 1)


if __name__ == "__main__":
    main()
