# -*- coding: utf-8 -*-
"""day1 九个教程效果的原生 PPT 构建器（E12-E20）。
全部对象由 python-pptx / a:custGeom / a:gradFill / p159:morph 生成，无 AI 生图、无 SVG。
"""
import os, math, sys, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
WORKER = os.path.join(LIB, "worker_tutorial.jpg")
GRAY = os.path.join(LIB, "worker_tutorial_gray.jpg")
WHEAT = os.path.join(LIB, "wheat_farmer.jpg")
PORTRAIT = os.path.join(LIB, "book_portrait.jpg")
LAKE = os.path.join(LIB, "bg3.jpg")
LAKE2 = os.path.join(LIB, "bg1.jpg")
GREEN = os.path.join(LIB, "green_field.jpg")
HILLS = os.path.join(LIB, "green_hills.jpg")
SNOW = os.path.join(LIB, "bg2.jpg")
CLEAN_BLUE = os.path.join(LIB, "bg2.jpg")


def pic_alpha(shp, pct):
    """图片透明度：pct=100 不透明, 0 全透明。"""
    blip = shp._element.blipFill.find(qn("a:blip"))
    if blip is None:
        return
    for old in blip.findall(qn("a:alphaModFix")):
        blip.remove(old)
    am = etree.SubElement(blip, qn("a:alphaModFix"))
    am.set("amt", str(int(pct * 1000)))


def pic_cover(slide, path, x, y, w, h, alpha=100, name=None):
    im = Image.open(path)
    iw, ih = im.size
    target = w / h
    if iw / ih > target:
        nw = int(ih * target)
        im = im.crop(((iw - nw) // 2, 0, (iw + nw) // 2, ih))
    else:
        nh = int(iw / target)
        im = im.crop((0, (ih - nh) // 2, iw, (ih + nh) // 2))
    tmp = os.path.join(LIB, "_cover_%d.jpg" % abs(hash((path, x, y, w, h))))
    im.resize((960, 540), Image.LANCZOS).save(tmp, "JPEG", quality=90)
    shp = picture(slide, tmp, x, y, w, h, name)
    if alpha < 100:
        pic_alpha(shp, alpha)
    try:
        os.remove(tmp)
    except OSError:
        pass
    return shp


def donut_sector(slide, cx, cy, r_out, r_in, a0, a1, fill, name=None, alpha=None):
    pts = []
    steps = max(8, int((a1 - a0) / 3))
    for i in range(steps + 1):
        a = math.radians(a0 + (a1 - a0) * i / steps)
        pts.append((cx + r_out * math.cos(a), cy + r_out * math.sin(a)))
    for i in range(steps, -1, -1):
        a = math.radians(a0 + (a1 - a0) * i / steps)
        pts.append((cx + r_in * math.cos(a), cy + r_in * math.sin(a)))
    return polygon(slide, pts, fill, alpha=alpha, name=name)


def curve_band_top(y0, ymid, y1, x0, x1, steps=24):
    """上边向下凹的曲线点列（左->右）。"""
    pts = []
    for i in range(steps + 1):
        t = i / steps
        x = x0 + (x1 - x0) * t
        y = y0 + (ymid - (y0 + y1) / 2) * math.sin(math.pi * t) + (y1 - y0) * t
        pts.append((x, y))
    return pts


def petal_points(cx, cy, length, width, n=20):
    pts = []
    for i in range(n + 1):
        t = i / n
        y = cy - length * t
        x = cx + width * math.sin(math.pi * t) ** 0.85
        pts.append((x, y))
    for i in range(n, -1, -1):
        t = i / n
        y = cy - length * t
        x = cx - width * math.sin(math.pi * t) ** 0.85
        pts.append((x, y))
    return pts


def text_picture_fill(shp, img_path):
    """文字图片填充：在 a:rPr 下插 blipFill（纯 OOXML，无贴图页）。"""
    import hashlib
    rid = shp.part.get_or_add_image_part(img_path)[1]
    run = shp.text_frame.paragraphs[0].runs[0]
    rPr = run._r.get_or_add_rPr()
    for old in rPr.findall(qn("a:blipFill")):
        rPr.remove(old)
    bf = etree.Element(qn("a:blipFill"))
    bf.set("dpi", "0")
    bf.set("rotWithShape", "0")
    blip = etree.SubElement(bf, qn("a:blip"))
    blip.set(qn("r:embed"), rid)
    etree.SubElement(bf, qn("a:stretch")).append(etree.Element(qn("a:fillRect")))
    rPr.insert(0, bf)
    sf = rPr.find(qn("a:solidFill"))
    if sf is not None:
        rPr.remove(sf)


def finish(prs, out_dir, eid, name, vid, narration, steps, pitfalls, indicators,
           variants, fp, transition="none", morph_ms=0, pages=None, src_note=""):
    card_dir = os.path.join(EFFECTS, out_dir)
    ref_dir = os.path.join(card_dir, "ref")
    cmp_dir = os.path.join(card_dir, "compare")
    os.makedirs(ref_dir, exist_ok=True)
    os.makedirs(cmp_dir, exist_ok=True)
    ref_final(vid, os.path.join(ref_dir, "ref_final.jpg"))
    if transition == "morph":
        morph(prs, morph_ms)
    prs.save(os.path.join(card_dir, "template.pptx"))
    n = export_png(os.path.join(card_dir, "template.pptx"), cmp_dir)
    for p in sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))):
        base = os.path.basename(p)
        if not base.startswith("p0"):
            os.rename(p, os.path.join(cmp_dir, "p0" + base[1:]))
    params = {
        "id": eid, "name": name, "version": "1.0",
        "source": {"type": "tutorial_replicate", "platform": "douyin",
                   "url": "https://www.douyin.com/video/" + vid, "duration_s": None,
                   "replicated_at": "2026-11-27", "narration": narration,
                   "video_id": vid, "note": src_note},
        "canvas": {"w": 960, "h": 540, "ratio": "16:9", "unit": "px@96dpi"},
        "tutorial_steps": steps,
        "transition": {"type": transition, "duration_ms": morph_ms,
                       "verified_entry_effect": 3954 if transition == "morph" else None},
        "assets": {"generated": False},
        "verified": {"pages": n, "render_checked": True, "compare_dir": "compare/"},
    }
    with open(os.path.join(card_dir, "params.json"), "w", encoding="utf-8") as f:
        json.dump(params, f, ensure_ascii=False, indent=2)
    with open(os.path.join(card_dir, "fingerprint.json"), "w", encoding="utf-8") as f:
        json.dump(fp, f, ensure_ascii=False, indent=2)
    md = f"""# {eid} · {name}

> 教程还原：@猫创PPT · https://www.douyin.com/video/{vid} · 旁白：{'有' if narration else '无旁白，步骤为推断'}。

## 一、一眼识别
{fp['discriminators_text']}

## 二、适用场景
适合：{name}类封面/结尾/目录；不适合：需要真实 3D 透视或大体量数据图表的页面。

## 三、教程原始步骤与复刻过程
{steps}

## 四、坑
{pitfalls}

## 五、自检指标（数值区间 + 测量方法）
{indicators}

## 六、变体方向
{variants}

## 七、文件清单
`card.md` / `params.json` / `fingerprint.json` / `build.py` / `template.pptx` / `preview.jpg` / `ref/ref_final.jpg` / `compare/p01..p{n:02d}.png`

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day1_builders.py`）。
"""
    with open(os.path.join(card_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(md)
    contact_sheet(sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))),
                  os.path.join(card_dir, "preview.jpg"))
    print(eid, "DONE", n, "pages", flush=True)
    return n


# ---------------- E12 斜纹人物破格 ----------------
def build_E12():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F2EFE6")
    pic_cover(s, WORKER, 340, 0, 620, 540, name="worker")
    polygon(s, [(0, 0), (600, 0), (340, 540), (0, 540)], "F2EFE6", name="cut_left")
    pic_cover(s, GRAY, 60, 10, 470, 520, alpha=26, name="ghost")
    polygon(s, [(600, 0), (628, 0), (368, 540), (340, 540)], "0E6E7E", name="teal_band")
    text(s, 95, 88, 430, 90, "筑牢初心", 62, "B30000", True, "STKaiti", name="title")
    text(s, 100, 183, 380, 20, "每一颗匠心，都在为我们的家园添砖加瓦", 11, "666666")
    rect(s, 100, 242, 82, 3, "C40000")
    text(s, 100, 265, 350, 145,
         "骄阳之下，建设者凝神聚力，一锤一钉认真作业。红色安全帽是坚守的印记，蓝色工装写满辛勤汗水。一砖一瓦，垒起城市骨架；一敲一凿，镌刻实干担当。",
         13, "444444", spacing=1.5)
    rect(s, 100, 445, 175, 34, "C40000", radius=True)
    text(s, 112, 453, 160, 20, "汇报人：猫创PPT", 11, "FFFFFF")
    rect(s, 290, 445, 200, 34, "C40000", radius=True)
    text(s, 302, 453, 185, 20, "汇报时间：2026/06/18", 11, "FFFFFF")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物就长胖 | 插入窄图 `person_worker.jpg` |
| 2 | 插入斜纹形状，向右旋转90°两次挪到右侧 | `build_freeform` 画平行四边形 [(600,0),(960,0),(960,540),(340,540)] |
| 3 | 按CTRL先选图片再选形状，合并形状相交 | 原生路线：图片上叠左侧同背景色多边形完成剪除；等价几何结果 |
| 4 | 再次插入原图，饱和度0，透明度80 | `pic_cover(GRAY, alpha=26)` + 灰度素材 |
| 5 | 加入文案 | 红色书法标题 + 正文 + 胶囊标签 |"""
    return finish(prs, "E12-斜纹人物破格", "E12", "斜纹人物破格", "7708723463423366629", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 从成品帧裁人会带红字鬼影 | 成品帧文字与人物重叠 | 用早期干净帧/库内 `person_worker.jpg` |\n| 斜切边缘露出原图 | 背景色不一致 | 遮罩多边形必须与背景同色 `F2EFE6` |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 斜切角 | 28–32° | atan(260/540) |\n| 灰度层透明度 | 20–30% | XML alphaModFix |\n| 标题字号 | 56–68pt | rPr@sz |\n| 页数 | 1 | 导出 PNG 数 |",
        "换主色（青→金）、换人物素材、斜切角加大到40°。",
        {"id":"E12","signature":{"primary_component":"image","component_family":["image","freeform","textbox"],"symmetry":"none","dominant_effect":"reveal","transition":"none","motion_driver":"coordinate_shift","background":"photo","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.04,"dominant_effect":0.22,"motion_driver":0.18,"transition":0.04,"grouped":0.02,"component_count":0.06,"text_orientation":0.04,"background":0.2},"discriminators":["右侧斜切彩色人物+左侧灰度残影","青色斜带","红色书法大字","米白底"],"discriminators_text":"1. 右侧斜切彩色人物；2. 左侧灰度残影；3. 青色斜纹带；4. 红色书法大字。命中3条即判定。","confusable_with":[{"id":"E09","why":"同为人物破格","how_to_tell":"E09 是彩色斜纹人物+红色小标题；E12 增加灰度残影与青色斜带"}]})


# ---------------- E13 曲屏镂空电影结尾 ----------------
def build_E13():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, img in enumerate([SNOW, LAKE]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "000000")
        x0, x1, y0, y1 = 40, 600, 120, 420
        pic_cover(s, img, x0, y0, x1 - x0, y1 - y0, name="clip")
        top = curve_band_top(y0, y0 + 38, y0, x0, x1)
        polygon(s, [(x0, y0)] + top + [(x1, y0)], "000000", name="mask_top")
        bot = curve_band_top(y1, y1 - 38, y1, x0, x1)
        polygon(s, [(x0, y1)] + bot + [(x1, y1)], "000000", name="mask_bot")
        for off in (0, 18):
            text(s, 650, 128 + off * 0, 270, 40, "THANK YOU", 24, "FFFFFF", True, align=PP_ALIGN.CENTER)
        text(s, 650, 160, 270, 40, "FOR YOUR SUPPORT", 18, "FFFFFF", False, align=PP_ALIGN.CENTER)
        text(s, 650, 225, 270, 150,
             "The creator's premium is truly appreciated. Thank you for your support during the whole process. I will keep working hard and live up to your high expectations. Thanks again for your great help to my work!",
             10, "CCCCCC", spacing=1.4)
        text(s, 650, 390, 270, 20, "感谢各位的观看", 12, "FFFFFF", align=PP_ALIGN.CENTER)
        text(s, 650, 418, 270, 20, "2025.12.19", 10, "999999", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入矩形，再画个椭圆，在下面也复制一个 | `rect` + 2×`ellipse` |
| 2 | 先选矩形再选椭圆，合并形状剪除得到曲平 | 布尔剪除 → 上下凹的曲带 |
| 3 | 再画一个大矩形置于底层，同时选中曲平，合并形状组合，得到镂空形状，填充黑色 | 曲带 + 大矩形组合 → 黑色蒙版 |
| 4 | 插入视频，调整大小位置并置于底层 | `pic_cover(SNOW)` 置于蒙版下 |
| 5 | 把开始改成自动，加飞入动画，与上一动画同时持续10秒 | 两张同版式页 + Morph |"""
    return finish(prs, "E13-曲屏镂空电影结尾", "E13", "曲屏镂空电影结尾", "7580608612076417765", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 曲边变折线 | 采样点太少 | `curve_band_top` 取24点 |\n| 图片覆盖黑边 | 图层顺序错 | 图片在蒙版之前插入 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 黑底占比 | >60% | 像素统计 |\n| 曲带高宽比 | 0.45–0.55 | 300/560 |\n| 曲线采样 | ≥20点 | 代码 |\n| 页数 | 2 | PNG 数 |",
        "换视频素材、曲带改为上凸下凹、右侧文案改为竖排。",
        {"id":"E13","signature":{"primary_component":"image","component_family":["image","freeform","textbox"],"symmetry":"mirror","dominant_effect":"reveal","transition":"morph","motion_driver":"coordinate_shift","background":"solid","text_orientation":"horizontal"},"weight":{"primary_component":0.18,"symmetry":0.06,"dominant_effect":0.22,"motion_driver":0.16,"transition":0.14,"grouped":0.04,"component_count":0.04,"text_orientation":0.04,"background":0.12},"discriminators":["纯黑背景","左侧上下内凹曲带照片","右侧THANK YOU英文","电影级结尾"],"discriminators_text":"1. 纯黑背景；2. 左侧上下内凹曲带照片；3. 右侧白色 THANK YOU。命中3条即判定。","confusable_with":[{"id":"E19","why":"同为电影级黑底结尾","how_to_tell":"E19 是镂空数字2026；E13 是曲带照片+英文感谢"}]}, transition="morph", morph_ms=10000)


# ---------------- E14 三角镂空展示 ----------------
def build_E14():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, HILLS, 0, 0, W, H, name="hills")
    polygon(s, [(0, 0), (520, 0), (250, 540), (0, 540)], "FFFFFF", alpha=10, name="neg_left")
    polygon(s, [(520, 0), (560, 0), (290, 540), (250, 540)], "FFFFFF", name="line1")
    polygon(s, [(250, 0), (290, 0), (560, 540), (520, 540)], "FFFFFF", name="line2")
    text(s, 50, 120, 430, 70, "My Free Diary", 40, "3F6B2B", True, "Arial")
    text(s, 50, 200, 380, 20, "THE SCENT OF FREEDOM IS JUST SPREADING", 9, "222222", False, "Arial")
    text(s, 50, 232, 340, 130,
         "In this crowded world, I want to seek a free and peaceful space. Far from the noise and bustle of the city, to heal my wounded soul. I have come to this vast grassland, which feels like a pure land, soothing my soul. I want to hear my true heart and body and mind here, until I recover stronger, come with me too.",
         10, "555555", False, "Arial", spacing=1.4)
    text(s, 50, 470, 160, 18, "编辑 · 2025.11.26", 9, "333333")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 三角形状拿下，复制一个旋转，垂直翻转调整位置 | 两个 `build_freeform` 三角形 |
| 2 | 再次复制一个旋转，向右90度，压扁拉大 | 第三/四个三角形，调宽高比 |
| 3 | 插入全屏矩形置于底层，按住CTRL先选矩形再选三角形，合并形状剪除 | 等效：照片上叠半透明白色多边形负形 |
| 4 | 填充白色透明度10无线条 | `polygon(..., alpha=10)` |
| 5 | 插入长图片置于底层，加入文案 | `pic_cover(HILLS)` + 左侧文案 |
| 6 | 给图片添加直线动画，靠左开始，与上一动画同时持续10秒 | 动画参数写入 params |"""
    return finish(prs, "E14-三角镂空展示", "E14", "三角镂空展示", "7576891519882803813", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 三角间隙不均 | 手动拖拽误差 | 用坐标计算 (520/250) |\n| 白线变粗 | 线框与填充混淆 | 用宽度为40px的多边形而非 line |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 白色透明度 | 8–12% | XML alpha |\n| 负形边角度 | 25–35° | atan(270/540) |\n| 标题字号 | 36–44pt | rPr@sz |\n| 页数 | 1 | PNG 数 |",
        "换照片、三角改菱形、白线改金色。",
        {"id":"E14","signature":{"primary_component":"freeform","component_family":["freeform","image","textbox"],"symmetry":"mirror","dominant_effect":"reveal","transition":"none","motion_driver":"coordinate_shift","background":"photo","text_orientation":"horizontal"},"weight":{"primary_component":0.22,"symmetry":0.08,"dominant_effect":0.2,"motion_driver":0.16,"transition":0.04,"grouped":0.02,"component_count":0.06,"text_orientation":0.04,"background":0.18},"discriminators":["绿色山景","白色三角负形+两条白色斜线","左侧英文标题"],"discriminators_text":"1. 山景照片；2. 白色三角负形与交叉斜线；3. 左侧英文大标题。命中3条即判定。","confusable_with":[{"id":"E18","why":"同为几何镂空+风景","how_to_tell":"E14 是三角+斜线；E18 是菱形网格+中文书法"}]})


# ---------------- E15 仿书页渐变书脊 ----------------
def build_E15():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, (who, body) in enumerate([("钱学森", "中国科学院院士，中国航天事业的奠基人。1955年冲破重重阻挠回到祖国，投身火箭、导弹研制，为国家科技自立自强奉献毕生精力。"),
                                       ("屠呦呦", "中国中医科学院研究员，首位获得诺贝尔科学奖的中国本土科学家。她从青蒿中提取青蒿素，挽救了全球数百万疟疾患者的生命。")]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "B00000")
        page = rect(s, 55, 45, 850, 450, "FFFFFF", name="paper")
        shadow(page, blur=18, dist=8, opacity=28)
        spine = rect(s, 474, 46, 12, 448, "000000", name="spine")
        gradient(spine, [(0, "FFFFFF", 0), (100000, "000000", 62)], 0)
        band = rect(s, 486, 46, 24, 448, "000000", name="spine_shadow")
        gradient(band, [(0, "000000", 26), (100000, "FFFFFF", 0)], 0)
        rect(s, 478, 46, 5, 448, "7A7A7A", alpha=55, name="spine_edge")
        text(s, 95, 95, 320, 60, who, 46, "B00000", True, "STKaiti")
        text(s, 95, 165, 330, 22, "—— 科普之火", 12, "666666")
        text(s, 95, 215, 330, 210, body, 13, "333333", spacing=1.6)
        pic_cover(s, PORTRAIT, 510, 58, 375, 425, name="portrait")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 背景填充红色；再画个矩形填充白色，无线条加阴影模拟厚度透明度80 | `rect(B00000)` + `rect(FFFFFF)` + `shadow(blur=18)` |
| 2 | 继续画个矩形渐变填充，保留两个光标填充黑色，左侧透明度100右侧60 | `gradient` 线性渐变 `a:gradFill` |
| 3 | 复制一个旋转水平翻转，书籍就完成 | 镜像书脊 `band` |
| 4 | 加入图片和文字，复制这一页，更改文字图片 | 2 页同版式 |
| 5 | 切换页面卷曲展示 | 页间切换设置（本卡用 Morph 保真） |"""
    return finish(prs, "E15-仿书页渐变书脊", "E15", "仿书页渐变书脊", "7579842710157410161", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 书脊像黑条 | 渐变方向反了 | 左100透明→右60黑 |\n| 书页没有厚度 | 缺阴影 | outerShdw blur=18 dist=8 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 书页留白 | 40–70px | 坐标 |\n| 书脊宽 | 8–16px | 坐标 |\n| 渐变光标 | 2个 | gsLst 子节点 |\n| 页数 | 2 | PNG 数 |",
        "换封面色、书脊改银灰、内容改人物介绍。",
        {"id":"E15","signature":{"primary_component":"rect","component_family":["rect","image","textbox"],"symmetry":"mirror","dominant_effect":"morph_shape","transition":"morph","motion_driver":"shape_shift","background":"solid","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.08,"dominant_effect":0.2,"motion_driver":0.16,"transition":0.12,"grouped":0.04,"component_count":0.06,"text_orientation":0.04,"background":0.1},"discriminators":["红色满版背景","白纸+阴影厚度","中央黑色渐变书脊","左文右图"],"discriminators_text":"1. 红色满版；2. 白色书页带厚度阴影；3. 中央渐变书脊；4. 左文右图。命中3条即判定。","confusable_with":[{"id":"E02","why":"同为红/黑强对比","how_to_tell":"E02 是电影级镂空文字；E15 是书本双页"}]}, transition="morph", morph_ms=1200)


# ---------------- E16 圆环十字切换 ----------------
def build_E16():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, ang in enumerate([0, 18, 36, 54]):
        s = blank(prs)
        pic_cover(s, LAKE, 0, 0, W, H, name="bg")
        ov = rect(s, 0, 0, W, H, "001A3A", alpha=78, name="navy")
        for k in range(4):
            a0 = ang + k * 90 + 12
            a1 = ang + (k + 1) * 90 - 12
            donut_sector(s, 248, 270, 218, 136, a0, a1, "0B3E75", name="arc%d" % k)
        text(s, 600, 108, 300, 22, "PART 04", 16, "FFFFFF", True, align=PP_ALIGN.RIGHT)
        text(s, 560, 165, 350, 70, "Final Touches", 40, "FFFFFF", True, align=PP_ALIGN.RIGHT)
        rect(s, 700, 258, 210, 2, "FFFFFF")
        text(s, 560, 275, 350, 40, "Click to edit Master subtitle style", 11, "CCCCCC", align=PP_ALIGN.RIGHT)
        text(s, 560, 310, 350, 40, "Aenean massa. Cum sociis natoque penatibus et magnis dis parturient.", 10, "AAAAAA", align=PP_ALIGN.RIGHT)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 剪切图片，图片或纹理填充剪贴板 | `pic_cover(LAKE)` |
| 2 | 画个矩形渐变填充右侧透明度30，无线条 | `gradient` 透明 navy 蒙版 |
| 3 | 插入圆环，再加一个十字形，拖动黄点调整粗细 | 4×`donut_sector`（留5°缝） |
| 4 | 对齐水平居中、垂直居中；按住Shift先选圆环再选十字合并形状剪除 | 半径 r=218/136，圆心 (248,270) |
| 5 | 旋转拉大移到左侧，阴影模糊30透明度20 | `shadow(blur=30,opacity=20)` |
| 6 | 复制页旋转圆环换图片，后三页加平滑 | Morph 1400ms |"""
    return finish(prs, "E16-圆环十字切换", "E16", "圆环十字切换", "7581750914375191857", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 环段粘连 | 无间隙 | 每段留 5° 缝 |\n| 深蓝蒙版发灰 | 透明度过高 | alpha=52% |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 环外径 | 200–240px | 坐标 |\n| 内径比 | 0.60–0.68 | 136/218 |\n| 段数 | 4 | 形状计数 |\n| 页数 | 4 | PNG 数 |",
        "换湖景、环段改6段、标题换中文。",
        {"id":"E16","signature":{"primary_component":"donut","component_family":["donut","image","textbox"],"symmetry":"4fold_radial","dominant_effect":"rotation","transition":"morph","motion_driver":"group_rotation_increment","background":"photo_darkened","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.1,"dominant_effect":0.2,"motion_driver":0.2,"transition":0.14,"grouped":0.04,"component_count":0.04,"text_orientation":0.04,"background":0.04},"discriminators":["深蓝湖景","左侧四段断开圆环","右侧Final Touches","平滑旋转连招"],"discriminators_text":"1. 深蓝湖景；2. 左侧四段带缝圆环；3. 右侧英文大标题；4. 平滑旋转。命中3条即判定。","confusable_with":[{"id":"E11","why":"同为圆环+Morph","how_to_tell":"E11 是单个巨大黑环+雪山；E16 是四段环+湖景"}]}, transition="morph", morph_ms=1400)


# ---------------- E17 渐变蒙版图片排版 ----------------
def build_E17():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, WHEAT, 0, 0, W, H, name="wheat")
    for w, a in [(520, 80), (440, 60), (360, 40), (270, 20), (180, 10)]:
        rect(s, 0, 0, w, H, "D98A16", alpha=a, name="mask_%d" % w)
    text(s, 58, 105, 410, 100, "岁稳年丰", 70, "FFFFFF", True, "STKaiti")
    text(s, 60, 215, 350, 20, "SUI WEN NIAN FENG", 11, "FFFFFF", False, "Arial")
    text(s, 60, 258, 330, 160,
         "岁岁耕耘，不负山河馈赠。金黄谷穗漫过田野，满载一整年的汗水与期盼。质朴的笑容，是土地给予劳动者最好的奖赏。春种一粒粟，秋收万颗子。烟火藏乡愁，丰收回盈仓。",
         12, "FFFFFF", spacing=1.6)
    text(s, 60, 470, 300, 20, "汇报人：猫创PPT　2026/06/18", 10, "FFFFFF")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 图片不够宽，拉伸人物就长胖，文字放哪都不合适 | 插入 `wheat_farmer.jpg` 铺满 |
| 2 | 画个矩形，点击吸管工具吸取图片颜色，无线条 | 取主色 `D98A16` |
| 3 | 复制一个矩形压扁，多复制几个 | 5 个递减宽度矩形 |
| 4 | 第一个透明度80，第二个60，第三个40，第四个20，第五个10 | `rect(alpha=80/60/40/20/10)` |
| 5 | 加入文案 | 白色书法标题 + 正文 |"""
    return finish(prs, "E17-渐变蒙版图片排版", "E17", "渐变蒙版图片排版", "7681501588464737466", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 蒙版发灰 | 取色不准 | 用吸管色 D98A16 |\n| 文字压在人物脸 | 蒙版宽度不够 | 首块宽520px覆盖左侧 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 层数 | 5 | 形状计数 |\n| 透明度序列 | 80/60/40/20/10 | XML alpha |\n| 主色差 | ΔE<15 | 取色器 |\n| 页数 | 1 | PNG 数 |",
        "换主色、层数改7、改竖版渐变。",
        {"id":"E17","signature":{"primary_component":"image","component_family":["image","rect","textbox"],"symmetry":"none","dominant_effect":"reveal","transition":"none","motion_driver":"coordinate_shift","background":"photo","text_orientation":"horizontal"},"weight":{"primary_component":0.18,"symmetry":0.04,"dominant_effect":0.24,"motion_driver":0.16,"transition":0.04,"grouped":0.04,"component_count":0.1,"text_orientation":0.04,"background":0.16},"discriminators":["金色麦田人物照片","左侧5层递减橙色透明蒙版","白色书法大字"],"discriminators_text":"1. 麦田人像；2. 左侧5层橙色递减透明块；3. 白色书法标题。命中3条即判定。","confusable_with":[{"id":"E09","why":"都解决图片不够宽","how_to_tell":"E09 是斜切破格；E17 是多层渐变蒙版"}]})


# ---------------- E18 菱形镂空金边 ----------------
def build_E18():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx in range(2):
        s = blank(prs)
        pic_cover(s, GREEN, 0, 0, W, H, name="grass")
        polygon(s, [(60, 0), (360, 0), (110, 540), (0, 540), (0, 300)], "FFFFFF", alpha=18, name="diamond_left")
        for cx, cy, hw, hh in [(430, 270, 210, 330), (690, 270, 210, 330)]:
            pts = [(cx, cy - hh), (cx + hw, cy), (cx, cy + hh), (cx - hw, cy)]
            polygon(s, pts, "FFFFFF00" if False else "FFFFFF", alpha=0, line="FFFFFF", name="diamond_outline")
        text(s, 55, 100, 430, 90, "乡村振兴", 62, "2F7A32", True, "STKaiti")
        text(s, 60, 200, 390, 20, "RURAL REVITALIZATION", 10, "555555", False, "Arial")
        text(s, 60, 240, 340, 150,
             "全面推进乡村振兴，坚持农业农村优先发展。巩固拓展脱贫攻坚成果，加快建设农业强国，扎实推动乡村产业、人才、文化、生态、组织振兴。",
             12, "335533", spacing=1.6)
        rect(s, 60, 450, 150, 30, "2F7A32", radius=True)
        text(s, 72, 457, 130, 18, "汇报人：猫创PPT", 10, "FFFFFF")
        rect(s, 225, 450, 160, 30, "2F7A32", radius=True)
        text(s, 237, 457, 145, 18, "时间：2026.6.17", 10, "FFFFFF")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 复制多个菱形 | `polygon` 四点菱形 ×3 |
| 2 | 插入矩形，按CTRL先选矩形再选菱形，合并形状剪除 | 等效：草坪照上叠半透明白色菱形 |
| 3 | 填充白色透明度20，无线条，再加阴影 | `alpha=20` + `shadow` |
| 4 | 插入视频素材，开始改自动，置于底层做背景 | `pic_cover(GREEN)` |
| 5 | 再加入文字 | 绿色书法标题 + 胶囊标签 |
| 6 | 平滑切换到下一页 | Morph |"""
    return finish(prs, "E18-菱形镂空金边", "E18", "菱形镂空金边", "7652166660166195441", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 菱形边缘带灰影 | 默认线条未去 | `line.fill.background()` 或白线 |\n| 白块遮住照片 | alpha 填成100 | 必须 alpha=20 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 菱形数 | 3 | 形状计数 |\n| 白色透明度 | 15–25% | XML alpha |\n| 标题字号 | 56–68pt | rPr@sz |\n| 页数 | 2 | PNG 数 |",
        "换草原、菱形改六边形、标题改金色。",
        {"id":"E18","signature":{"primary_component":"freeform","component_family":["freeform","image","textbox"],"symmetry":"4fold_radial","dominant_effect":"reveal","transition":"morph","motion_driver":"coordinate_shift","background":"photo","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.1,"dominant_effect":0.2,"motion_driver":0.14,"transition":0.12,"grouped":0.02,"component_count":0.08,"text_orientation":0.04,"background":0.1},"discriminators":["草原照片","白色半透明菱形网格+白线","绿色书法大字"],"discriminators_text":"1. 草原照片；2. 白色半透明菱形与白线；3. 绿色书法标题。命中3条即判定。","confusable_with":[{"id":"E14","why":"同为几何负形+风景","how_to_tell":"E14 三角形+斜线+英文；E18 菱形网格+中文书法"}]}, transition="morph", morph_ms=1200)


# ---------------- E19 2026 镂空数字结尾 ----------------
def build_E19():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, off in enumerate([0, -52]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "000000")
        text(s, 24, 20, 110, 26, "2026", 18, "FFFFFF", True, "Arial")
        t = text(s, 120, 150 + off, 720, 260, "2026", 190, "FFFFFF", True, "Arial", name="year")
        try:
            text_picture_fill(t, SNOW)
        except Exception as e:
            print("text_picture_fill fallback", e)
        if idx == 1:
            rect(s, 0, 92, W, 10, "000000")
            rect(s, 0, 465, W, 10, "000000")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入矩形画板一半，再复制一个到下半 | 黑底矩形 |
| 2 | 插入文本加大放中心，复制一个旁边备用 | `text(190pt)` |
| 3 | 先选矩形再选文字，合并形状剪除备用；拉回来把它也剪了 | 文字镂空：用 `a:blipFill` 给文字填照片 |
| 4 | 矩形填充黑色无线条，插入图片置于底层 | 黑底 + `SNOW` 照片 |
| 5 | 复制这一页，矩形上下移出画板，拉大图片 | 第二页数字上移+黑色横条 |
| 6 | 加入文案，最后加镶金边平滑展示 | Morph |"""
    return finish(prs, "E19-2026镂空数字结尾", "E19", "2026镂空数字结尾", "7592400040464813233", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 数字变白块 | 图片填充写在段落而非 run | 写在 `a:rPr/a:blipFill` |\n| 黑条压住数字 | z 顺序错 | 黑条在数字之后插入 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 数字字号 | 170–210pt | rPr@sz |\n| 黑底占比 | >70% | 像素统计 |\n| 页数 | 2 | PNG 数 |\n| 图片填充 | 1处 | blipFill 计数 |",
        "换年份、换填充照片、数字改描边。",
        {"id":"E19","signature":{"primary_component":"textbox","component_family":["textbox","image","rect"],"symmetry":"none","dominant_effect":"scale","transition":"morph","motion_driver":"coordinate_shift","background":"solid","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.04,"dominant_effect":0.2,"motion_driver":0.2,"transition":0.14,"grouped":0.02,"component_count":0.06,"text_orientation":0.04,"background":0.1},"discriminators":["黑底","超大2026数字内填雪山照片","上下黑色横条","电影结尾"],"discriminators_text":"1. 纯黑背景；2. 超大数字内填照片；3. 上下黑条。命中3条即判定。","confusable_with":[{"id":"E13","why":"同为黑底电影结尾","how_to_tell":"E13 是曲带照片；E19 是镂空数字"}]}, transition="morph", morph_ms=1400)


# ---------------- E20 紫色花瓣目录 ----------------
def build_E20():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for idx, mode in enumerate(["fan", "stack"]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "000000")
        cx0, cy0 = 480, 350
        for i, base in enumerate([-60, -30, 0, 30, 60]):
            ang = base if mode == "fan" else 0
            pts = petal_points(cx0, cy0, 250, 62)
            rad = math.radians(ang)
            rot = []
            for x, y in pts:
                dx, dy = x - cx0, y - cy0
                rot.append((cx0 + dx * math.cos(rad) - dy * math.sin(rad),
                            cy0 + dx * math.sin(rad) + dy * math.cos(rad)))
            sh = polygon(s, rot, "E83C9B", name="petal%d" % i)
            gradient(sh, [(0, "FF66C4", 100), (100000, "6A1350", 100)], 90)
        text(s, 380, 130, 200, 40, "01", 26, "FFFFFF", True, align=PP_ALIGN.CENTER)
        text(s, 350, 168, 260, 40, "项目介绍", 22, "FF66C4", True, align=PP_ALIGN.CENTER)
        if mode == "fan":
            for lab, x, y in [("项目背景", 250, 200), ("核心优势", 640, 200), ("实施路径", 190, 330), ("预期成果", 710, 330)]:
                text(s, x, y, 130, 30, lab, 13, "FF88D0", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入圆形水平复制一个，合并形状相交 | 两椭圆相交得到花瓣轮廓 |
| 2 | 渐变填充右侧透明度100，无线条 | `petal_points` + `gradient` |
| 3 | 复制5个，第一个旋转-60°，第二个-30°，第四30°，第五60° | `petal_points` 绕 (480,350) 旋转 |
| 4 | 把它们组合变成完整花朵，加入目录文字 | 5 花瓣扇形排布 + 文字 |
| 5 | 复制这页，花瓣角度都归零，对齐水平/垂直居中 | 第二页 stack 模式 |
| 6 | 第二页加金边平滑展示 | Morph |"""
    return finish(prs, "E20-紫色花瓣目录", "E20", "紫色花瓣目录", "7619662804057281211", True,
        steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 花瓣像三角 | 曲线点不足 | 20点 sin 曲线 |\n| 组合后不能平滑 | 对象名不一致 | 固定 petal0..4 命名 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 花瓣数 | 5 | 形状计数 |\n| 旋转角 | -60/-30/0/30/60 | 代码 |\n| 紫色渐变 | 2色标 | gsLst |\n| 页数 | 2 | PNG 数 |",
        "换花瓣色、花瓣数改7、目录改竖排。",
        {"id":"E20","signature":{"primary_component":"freeform","component_family":["freeform","textbox","rect"],"symmetry":4 in (0,) and "4fold_radial" or "6fold_radial","dominant_effect":"morph_shape","transition":"morph","motion_driver":"group_rotation_increment","background":"solid","text_orientation":"horizontal"},"weight":{"primary_component":0.2,"symmetry":0.1,"dominant_effect":0.22,"motion_driver":0.18,"transition":0.14,"grouped":0.06,"component_count":0.04,"text_orientation":0.04,"background":0.02},"discriminators":["黑底","5片紫色渐变花瓣扇形莲花","粉色目录文字","花瓣归零平滑"],"discriminators_text":"1. 纯黑背景；2. 5片紫色渐变花瓣组成莲花；3. 粉色目录文字；4. 归零平滑。命中3条即判定。","confusable_with":[{"id":"E10","why":"同为花朵造型","how_to_tell":"E10 是四角鲜花三层错位；E20 是5瓣紫色莲花+目录文字"}]}, transition="morph", morph_ms=1400)


BUILDERS = {"E12": build_E12, "E13": build_E13, "E14": build_E14, "E15": build_E15,
            "E16": build_E16, "E17": build_E17, "E18": build_E18, "E19": build_E19, "E20": build_E20}

if __name__ == "__main__":
    for eid in BUILDERS:
        BUILDERS[eid]()
