#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""效果库反推匹配器

用法:
    python match.py --query <fingerprint_query.json> [--topk 3] [--json]

判定档位: >=0.75 命中 / 0.45-0.75 近似 / <0.45 未命中
"""
import argparse
import json
import os
import sys

LIB = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INDEX = os.path.join(LIB, "INDEX.json")
EFFECTS = os.path.join(LIB, "effects")

ENUM_FIELDS = [
    "primary_component", "symmetry", "dominant_effect",
    "transition", "text_orientation", "background", "motion_driver",
]

# 同族关系：同族得 0.5 分
FAMILY = {
    "primary_component": [
        {"donut", "ellipse", "pie", "arc"},
        {"rect", "roundRect", "shape"},
        {"image", "photo"},
        {"chart", "bar", "line", "piechart"},
        {"text", "textbox"},
    ],
    "dominant_effect": [
        {"rotation", "cube_rotate", "shape_morph"},
        {"translate", "coordinate_shift", "push_transition"},
        {"scale", "zoom_focus"},
        {"fade", "reveal", "grid_reveal", "typewriter"},
        {"number", "number_roll", "chart_grow"},
        {"particle", "light_sweep"},
    ],
    "motion_driver": [
        {"group_rotation_increment", "coordinate_shift"},
        {"per_element_entrance", "path_follow"},
    ],
}


def _same_family(field, a, b):
    if a is None or b is None:
        return False
    for grp in FAMILY.get(field, []):
        if a in grp and b in grp:
            return True
    return False


def _match_enum(field, q, c):
    if q is None or c is None:
        return None  # 缺测，不参与
    if str(q) == str(c):
        return 1.0
    if _same_family(field, q, c):
        return 0.5
    return 0.0


def _match_num(q, c):
    if q is None or c is None:
        return None
    q, c = float(q), float(c)
    if q == 0 and c == 0:
        return 1.0
    return 1.0 - min(1.0, abs(q - c) / max(q, c, 1.0))


def _match_bool(q, c):
    if q is None or c is None:
        return None
    return 1.0 if bool(q) == bool(c) else 0.0


def score_card(query, card_fp):
    weight = card_fp.get("weight", {})
    sig = card_fp.get("signature", {})
    detail = {}
    total_w = 0.0
    acc = 0.0
    for f, w in weight.items():
        q = query.get(f)
        if f in ENUM_FIELDS:
            s = _match_enum(f, q, sig.get(f))
        elif f == "component_count":
            s = _match_num(q, sig.get(f))
        elif f == "grouped":
            s = _match_bool(q, sig.get(f))
        else:
            s = None
        if s is None:
            detail[f] = {"score": None, "weight": w, "note": "缺测，权重已重分配"}
            continue
        detail[f] = {"score": round(s, 3), "weight": w,
                     "query": q, "card": sig.get(f)}
        acc += w * s
        total_w += w
    final = acc / total_w if total_w > 0 else 0.0
    return round(final, 3), detail


def verdict(s):
    if s >= 0.75:
        return "命中"
    if s >= 0.45:
        return "近似"
    return "未命中"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--query", required=True, help="fingerprint_query.json 路径")
    ap.add_argument("--topk", type=int, default=3)
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    with open(args.query, encoding="utf-8") as f:
        q = json.load(f)
    query = q.get("signature", q)

    with open(INDEX, encoding="utf-8") as f:
        index = json.load(f)

    results = []
    for t in index["techniques"]:
        if t.get("status") != "done" or not t.get("folder"):
            continue
        fp_path = os.path.join(EFFECTS, t["folder"], "fingerprint.json")
        if not os.path.exists(fp_path):
            continue
        with open(fp_path, encoding="utf-8") as f:
            card_fp = json.load(f)
        s, detail = score_card(query, card_fp)
        results.append({
            "id": t["id"], "name": t["name"], "folder": t["folder"],
            "score": s, "verdict": verdict(s), "detail": detail,
            "discriminators": card_fp.get("discriminators", []),
        })

    results.sort(key=lambda r: -r["score"])
    top = results[: args.topk]

    if args.json:
        print(json.dumps(top, ensure_ascii=False, indent=2))
        return

    print("=" * 64)
    print(f"查询件: {os.path.basename(args.query)}")
    print("=" * 64)
    if not top:
        print("库中没有已完成的卡（status=done）。请先录入至少一张卡。")
        return
    for i, r in enumerate(top, 1):
        print(f"\n[{i}] {r['id']} {r['name']}   score={r['score']}   → {r['verdict']}")
        for f, d in r["detail"].items():
            if d["score"] is None:
                print(f"      {f:<20} --   ({d['note']})")
            else:
                flag = "OK " if d["score"] >= 1.0 else ("~  " if d["score"] >= 0.5 else "X  ")
                print(f"      {flag}{f:<20} q={d['query']}  card={d['card']}  s={d['score']}")
        if r["verdict"] == "近似" and r["discriminators"]:
            print("      该卡独有特征（需人工复核是否一致）:")
            for d in r["discriminators"]:
                print(f"        - {d}")
    print("\n" + "=" * 64)
    print("判定: " + top[0]["verdict"] + "  →  " + top[0]["id"] + " " + top[0]["name"])
    if top[0]["verdict"] == "近似":
        print("近似档：需出具《差异说明》，改造后另存新卡（E21 起），不覆盖原卡。")
    elif top[0]["verdict"] == "未命中":
        print("未命中：走完整还原流程，产出新卡。工期翻倍，需提前告知客户。")


if __name__ == "__main__":
    main()
