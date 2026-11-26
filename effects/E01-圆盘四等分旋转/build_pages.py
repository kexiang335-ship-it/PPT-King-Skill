import json, subprocess, sys, os

SKILL = r"C:/Users/邵柯翔/.workbuddy/plugins/cache/workbuddy-builtin/workbuddy-pptx/5.11.3-wb.43806934.gecace0f7.ha395516167d4/skills/workbuddy-pptx"
EDS = os.path.join(SKILL, "scripts", "edsdk.py")
ASSETS = r"D:/Workbuddy中国版工作路径/spaces/2026_11_23_15-54-09/projects/ppt_spin/assets"
PY = sys.executable


def call(tool, **kw):
    args = [PY, EDS, "call", tool, "file_id=spin"]
    for k, v in kw.items():
        if isinstance(v, (list, dict)):
            args.append(f"{k}={json.dumps(v, ensure_ascii=False)}")
        else:
            args.append(f"{k}={v}")
    r = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "").strip()
    last = [l for l in out.splitlines() if l.strip().startswith("{")]
    if not last:
        raise RuntimeError(f"{tool} failed: {out[-400:]} {r.stderr[-200:]}")
    return json.loads(last[-1])


TITLES = {
    2: "Easy editing",
    3: "Icon library",
    4: "Smart layout",
    5: "Clean visual",
    6: "Fast delivery",
    7: "Great impact",
}
BGS = {2: "bg3", 3: "bg4", 4: "bg5", 5: "bg6", 6: "bg1", 7: "bg2"}

for p in range(2, 8):
    info = call("slide_get_page_info", page_index=p)
    shapes = info["shapes"]
    pic = next(s["id"] for s in shapes if s["type"] == "picture")
    grp = next(s["id"] for s in shapes if s["type"] == "group")
    title = next(s["id"] for s in shapes if (s.get("text") or "").strip() and "●" not in (s.get("text") or ""))

    call("slide_set_shape_properties", page_index=p, shape_id=grp, rotation=90 * p)
    call("slide_remove_shapes", page_index=p, shape_ids=[pic])
    r = call("slide_add_image", page_index=p, x=0, y=0, w=960, h=540,
             image=f"{ASSETS}/{BGS[p]}.jpg")
    info2 = call("slide_get_page_info", page_index=p)
    newpic = [s["id"] for s in info2["shapes"] if s["type"] == "picture"][-1]
    call("slide_reorder_shape", page_index=p, shape_ids=[newpic], op=0)
    call("slide_set_text", page_index=p, shape_id=title, text=TITLES[p])
    print(f"page {p+1}: rot={90*p} bg={BGS[p]} title={TITLES[p]} ok")

print("ALL DONE")
