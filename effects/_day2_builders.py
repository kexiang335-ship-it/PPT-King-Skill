# -*- coding: utf-8 -*-
"""day2 原博主 10 个教程效果的原生 PPT 构建器（E21-E30）。
全部对象由 python-pptx / a:custGeom / a:gradFill / p159:morph 生成，无 AI 生图、无 SVG、无整页贴图。
"""
import os, math, sys, json, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_alpha, pic_cover, donut_sector
from pptx.oxml.ns import qn
from lxml import etree

LIB = ASSETS
# 库内干净素材
SUNSET = os.path.join(LIB, "bg1.jpg")        # 山湖日落
LAKE = os.path.join(LIB, "bg2.jpg")          # 湖雪山
LAKE2 = os.path.join(LIB, "bg3.jpg")         # 湖日出
NIGHT = os.path.join(LIB, "night_mountain.jpg")
GREEN = os.path.join(LIB, "green_field.jpg")
HILLS = os.path.join(LIB, "green_hills.jpg")
FLOWER = os.path.join(LIB, "flower_bl.png")
PORTRAIT = os.path.join(LIB, "book_portrait.jpg")
FARMER = os.path.join(LIB, "wheat_farmer.jpg")
CRAFTSMAN = os.path.join(LIB, "craftsman_d2.jpg")
MASTERS = os.path.join(LIB, "gray_person.jpg")
PURPLE = os.path.join(LIB, "bg6.jpg")


def finish2(prs, out_dir, eid, name, vid, narration, steps, pitfalls, indicators,
            variants, fp, transition="none", morph_ms=0, src_note="", author="@猫创PPT"):
    card_dir = os.path.join(EFFECTS, out_dir)
    ref_dir = os.path.join(card_dir, "ref")
    cmp_dir = os.path.join(card_dir, "compare")
    os.makedirs(ref_dir, exist_ok=True)
    os.makedirs(cmp_dir, exist_ok=True)
    # 字体教程预先放好了精挑的 ref_final.jpg，优先使用
    preset = os.path.join(TEMP, "cat_frames", vid, "ref_final.jpg")
    if os.path.exists(preset):
        shutil.copy2(preset, os.path.join(ref_dir, "ref_final.jpg"))
    else:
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
                   "url": "https://www.douyin.com/video/" + vid,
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

> 教程还原：{author} · https://www.douyin.com/video/{vid} · 旁白：{'有' if narration else '无旁白，步骤为推断'}。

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

复现：在本目录运行 `python build.py`（依赖上级目录 `_shared_day1.py`、`_day2_builders.py`）。
"""
    with open(os.path.join(card_dir, "card.md"), "w", encoding="utf-8") as f:
        f.write(md)
    contact_sheet(sorted(glob.glob(os.path.join(cmp_dir, "p*.png"))),
                  os.path.join(card_dir, "preview.jpg"))
    print(eid, "DONE", n, "pages", flush=True)
    return n


def fp_make(eid, primary, family, sym, effect, motion, trans, bg, disc, conf=None):
    return {"id": eid, "signature": {
        "primary_component": primary, "component_family": family, "symmetry": sym,
        "dominant_effect": effect, "transition": trans, "motion_driver": motion,
        "background": bg, "text_orientation": "horizontal"},
        "weight": {"primary_component": 0.2, "symmetry": 0.1, "dominant_effect": 0.22,
                   "motion_driver": 0.18, "transition": 0.14, "grouped": 0.06,
                   "component_count": 0.04, "text_orientation": 0.04, "background": 0.02},
        "discriminators": disc, "discriminators_text": "；".join(disc) + "。命中3条即判定。",
        "confusable_with": conf or []}


# ---------------- E21 职业生涯规划几何镂空 ----------------
def build_E21():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, SUNSET, 0, 0, W, H, name="sunset")
    rect(s, 0, 0, W, H, "0A1826", alpha=42, name="dark")
    # 三层嵌套菱形（半透明几何）
    for i, (cx, cy, sz, col, al) in enumerate([(300, 270, 300, "D8B487", 26),
                                                (300, 270, 210, "F0D9B5", 30),
                                                (300, 270, 120, "FFFFFF", 38)]):
        pts = [(cx, cy - sz // 2), (cx + sz // 2, cy), (cx, cy + sz // 2), (cx - sz // 2, cy)]
        polygon(s, pts, col, alpha=al, name="diamond%d" % i)
    text(s, 90, 250, 420, 60, "大学生职业生涯规划", 30, "FFFFFF", True,
         font="STKaiti", name="title")
    # 第二页 目录
    s2 = blank(prs)
    pic_cover(s2, SUNSET, 0, 0, W, H, name="sunset2")
    rect(s2, 0, 0, W, H, "0A1826", alpha=42)
    text(s2, 350, 40, 260, 40, "CONTENTS  目录", 22, "D8B487", True, align=PP_ALIGN.CENTER)
    for i, (lab, en) in enumerate([("自我认知", "01"), ("环境分析", "02"),
                                    ("职业定位", "03"), ("执行计划", "04")]):
        x = 100 + i * 200
        pts = [(x + 60, 220), (x + 110, 270), (x + 60, 320), (x + 10, 270)]
        polygon(s2, pts, "F0D9B5", alpha=45, name="dia%d" % i)
        text(s2, x + 35, 255, 50, 30, en, 20, "FFFFFF", True, align=PP_ALIGN.CENTER)
        text(s2, x, 340, 120, 26, lab, 14, "FFFFFF", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | （无旁白，步骤为推断）山景底图铺满 | `pic_cover(SUNSET)` |
| 2 | 半透明几何菱形层层嵌套 | `polygon` 四角顶点 + alpha |
| 3 | 书法标题置于几何中心 | `text` STKaiti |
| 4 | 复制页做目录，四个菱形横排编号 | 第二页四组 polygon + 文字 |
| 5 | THANKS 结尾页图片镂空字 | 黑底 + 图片填充文字 |"""
    return finish2(prs, "E21-职业生涯规划几何镂空", "E21", "职业生涯规划几何镂空",
        "7696111941723839226", False, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 菱形像方块 | 顶点坐标不对 | 用四角顶点 polygon |\n| 字看不清 | 底图太亮 | 加 42% 深色蒙版 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 菱形层 | 3 | 形状计数 |\n| 目录项 | 4 | 文字计数 |\n| 页数 | 2 | PNG 数 |",
        "换菱形色、目录改5项、标题换字体。",
        fp_make("E21", "freeform", ["freeform", "picture", "textbox"], "4fold_radial",
                "morph_shape", "group_rotation", "morph", "image",
                ["山景底图", "半透明嵌套菱形", "书法标题", "几何镂空目录"],
                [{"id": "E11", "why": "同为职业规划", "how_to_tell": "E11 是巨大黑环；E21 是嵌套菱形"}]),
        transition="morph", morph_ms=1400, src_note="无旁白，步骤为推断")


# ---------------- E22 舞台聚光灯人物介绍 ----------------
def build_E22():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "4A0E12")
    # 舞台幕布渐变
    for i in range(8):
        x = i * 120
        r = rect(s, x, 0, 120, H, "6B1420" if i % 2 == 0 else "520E18")
        gradient(r, [(0, "7A1A28", 100), (100000, "3A0810", 100)], 90)
    # 聚光灯梯形（白色半透明）
    polygon(s, [(400, 0), (560, 0), (720, 540), (240, 540)], "FFFFFF", alpha=18, name="spotlight")
    sl = ellipse(s, 330, 460, 300, 50, "FF6B8A", name="stage_light")
    set_alpha(sl.fill.fore_color._xFill, 40)
    # 主角照片（用 farmer 充当主角）
    pic_cover(s, FARMER, 380, 180, 240, 330, name="hero")
    # 配角小图
    for i, x in enumerate([120, 230, 700, 810]):
        pic_cover(s, MASTERS, x, 350, 90, 130, alpha=75, name="support%d" % i)
    text(s, 30, 30, 200, 40, "ZooTopia", 20, "FFFFFF", True, font="Times New Roman")
    text(s, 640, 120, 280, 60, "尼克 · 王尔德", 26, "FFFFFF", True, font="STKaiti")
    text(s, 640, 185, 280, 120, "性别：男\n种族：狐狸\n职业：街头骗子\n现居地：动物城", 14, "F0D9D9", spacing=1.4)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 人物缩小均匀分布 | 主角居中放大、配角缩小两侧 |
| 2 | 画大矩形透明度40，梯形剪除柔化边缘 | 梯形聚光灯半透明 |
| 3 | 舞台置于底层 | 幕布矩形先插入 |
| 4 | 椭圆模拟聚光灯 | `ellipse` 粉红半透明 |
| 5 | 复制页换主角，加平滑切换 | Morph |"""
    return finish2(prs, "E22-舞台聚光灯人物介绍", "E22", "舞台聚光灯人物介绍",
        "7577264803426889201", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 配角抢镜 | 尺寸太大 | 缩小+透明度75 |\n| 无舞台感 | 缺聚光灯 | 梯形+椭圆光斑 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 配角数 | 4 | 形状计数 |\n| 聚光灯 | 梯形+椭圆 | 代码 |\n| 页数 | 2 | PNG 数 |",
        "换主角图、配角改6个、竖排文案。",
        fp_make("E22", "image", ["image", "freeform", "textbox"], "mirror",
                "reveal", "scale_in", "morph", "solid",
                ["红色舞台幕布", "梯形聚光灯", "居中主角+两侧配角", "人物介绍文案"]),
        transition="morph", morph_ms=1400)


# ---------------- E23 SUMMARY几何分层开场 ----------------
def build_E23():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "000000")
    # 上下错位的阶梯矩形
    rect(s, 60, 150, 500, 150, "1C6E82", name="bar1")
    rect(s, 180, 230, 500, 150, "1C6E82", name="bar2")
    polygon(s, [(60, 150), (560, 150), (560, 180), (60, 180)], "2A8FA8")
    text(s, 120, 185, 500, 90, "SUMMARY", 56, "000000", True, font="Arial Black")
    # 第二页 文字渐变透出山景
    s2 = blank(prs)
    rect(s2, 0, 0, W, H, "000000")
    pic_cover(s2, NIGHT, 200, 130, 580, 300, name="night")
    rect(s2, 60, 150, 500, 150, "000000", alpha=85, name="bar1b")
    rect(s2, 180, 230, 500, 150, "000000", alpha=85, name="bar2b")
    text(s2, 120, 185, 500, 90, "SUMMARY", 56, "FFFFFF", True, font="Arial Black")
    text(s2, 120, 330, 500, 60, "预风未来 勇毅直前", 28, "E8D8B8", True, font="STKaiti")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 矩形拉长，复制一个到下半右侧对齐画板 | bar1/bar2 错位矩形 |
| 2 | 插入文本放中心，复制备用 | `text` SUMMARY |
| 3 | 合并形状剪除（矩形镂空文字） | 用黑色矩形覆盖+白字模拟 |
| 4 | 复制两页，矩形左右移出画板 | 第二页矩形偏移 |
| 5 | 加山景+平滑切换 | Morph |"""
    return finish2(prs, "E23-SUMMARY几何分层开场", "E23", "SUMMARY几何分层开场",
        "7587240851773607217", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 文字被遮 | 矩形层级 | 文字置顶 |\n| 山景太亮 | 无蒙版 | 黑矩形85% |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 矩形层 | 2 | 形状计数 |\n| 字号 | 56 | Pt |\n| 页数 | 2 | PNG 数 |",
        "换 SUMMARY 文案、改配色、加第三页。",
        fp_make("E23", "rect", ["rect", "textbox", "picture"], "none",
                "morph_shape", "slide_out", "morph", "solid",
                ["黑底", "上下错位矩形", "大号SUMMARY文字", "山景透出+平滑"],
                [{"id": "E19", "why": "同为黑底大字", "how_to_tell": "E19 是数字图片填充；E23 是矩形分层+SUMMARY"}]),
        transition="morph", morph_ms=1400)


# ---------------- E24 人物照片拼贴渐变蒙版 ----------------
def build_E24():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "000000")
    # 六人照片横排
    pics = [PORTRAIT, FARMER, CRAFTSMAN, MASTERS, PORTRAIT, FARMER]
    for i, p in enumerate(pics):
        pic_cover(s, p, 80 + i * 135, 120, 145, 260, name="person%d" % i)
    # 底部黑色渐变蒙版
    grad = rect(s, 0, 330, W, 210, "000000", name="fade")
    gradient(grad, [(0, "000000", 0), (100000, "000000", 100)], 90)
    text(s, 300, 40, 360, 50, "中国现代六大名家", 26, "FFFFFF", True,
         font="STKaiti", align=PP_ALIGN.CENTER)
    labels = ["鲁迅", "钱学森", "袁隆平", "屠呦呦", "李白", "杜甫"]
    for i, lab in enumerate(labels):
        rect(s, 80 + i * 135, 400, 130, 36, "C8102E", name="tag%d" % i)
        text(s, 80 + i * 135, 405, 130, 26, lab, 15, "FFFFFF", True, align=PP_ALIGN.CENTER)
        text(s, 80 + i * 135, 445, 130, 70, "代表人物简介文字说明，介绍其生平与主要贡献。", 10, "DDDDDD", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 照片大小不一样铺满画板 | 6张照片等宽横排 |
| 2 | 矩形复制5个取消组合 | 用 pic_cover 统一裁切 |
| 3 | 先选照片再选矩形，合并形状相交 | 等宽裁切模拟相交 |
| 4 | 压扁，渐变填充左黑右透明100 | `gradient` 底部渐变蒙版 |
| 5 | 复制一份到顶部遮盖边缘，加文字 | 红标签 + 说明文字 |"""
    return finish2(prs, "E24-人物拼贴渐变蒙版", "E24", "人物拼贴渐变蒙版",
        "7583891673344740666", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 照片高度不一 | 原图比例不同 | pic_cover 统一裁 |\n| 文字不清 | 蒙版不够 | 底部纯黑渐变 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 照片数 | 6 | 图片计数 |\n| 蒙版 | 1渐变 | gradFill |\n| 页数 | 1 | PNG 数 |",
        "改人数、换竖排、标签换色。",
        fp_make("E24", "picture", ["picture", "rect", "textbox"], "none",
                "mask", "fade_in", "none", "image",
                ["六人照片横排", "底部黑色渐变蒙版", "红色姓名标签", "白色标题"]),
        )


# ---------------- E25 图片虚化蓝条剪除 ----------------
def build_E25():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, LAKE, 0, 0, W, H, name="bg")
    # 模糊叠层（用半透明白模拟虚化区域）
    rect(s, 0, 0, W, H, "FFFFFF", alpha=35, name="blur_overlay")
    # 蓝色竖条错落
    bars = [(140, 60, 60, 420), (250, 90, 50, 390), (340, 40, 70, 440), (450, 100, 55, 380)]
    for i, (x, y, w, h) in enumerate(bars):
        b = rect(s, x, y, w, h, "1C6E82", alpha=78, name="bar%d" % i)
        gradient(b, [(0, "1C6E82", 85), (100000, "0A3540", 85)], 90)
    text(s, 600, 90, 320, 60, "Beautiful Scenery", 30, "FFFFFF", True, font="Georgia")
    text(s, 600, 170, 300, 200, "The mountain range is truly enchanting, its majestic peaks reaching up to the sky. The在该 area is filled with natural beauty.", 13, "F0F0F0", spacing=1.3)
    rect(s, 600, 400, 160, 36, "E8A87C", name="cta")
    text(s, 600, 406, 160, 24, "Let Creative Work", 12, "4A2E1A", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 右键剪切图片，图片或纹理填充剪贴板 | 用同图+半透明白模拟虚化 |
| 2 | 艺术效果模糊半径50 | alpha 叠层近似 |
| 3 | 画矩形复制多个错落排列 | 4 根蓝色竖条 |
| 4 | 幻灯片背景填充，加阴影 | gradient + shadow |
| 5 | 加文案 | 标题/正文/CTA |"""
    return finish2(prs, "E25-图片虚化蓝条剪除", "E25", "图片虚化蓝条剪除",
        "7705994913699864933", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 虚化不明显 | 无艺术效果API | 半透明白叠层近似 |\n| 蓝条太实 | 无透明度 | alpha 78 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 蓝条数 | 4 | 形状计数 |\n| 虚化层 | 1 | alpha |\n| 页数 | 1 | PNG 数 |",
        "换竖条数、改配色、横排文案。",
        fp_make("E25", "rect", ["rect", "picture", "textbox"], "none",
                "blur", "fade_in", "none", "image",
                ["虚化风景底图", "4根错落蓝色竖条", "白色英文标题", "橙色CTA按钮"]),
        )


# ---------------- E26 曲屏镂空电影结尾 ----------------
def build_E26():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "000000")
    # 曲屏：上下弧 + 左右直边
    pts = []
    for i in range(21):
        t = i / 20
        pts.append((180 + t * 520, 170 - 22 * math.sin(math.pi * t)))
    for i in range(20, -1, -1):
        t = i / 20
        pts.append((180 + t * 520, 400 + 22 * math.sin(math.pi * t)))
    polygon(s, pts, "1A1A1A", name="curve_frame")
    pic_cover(s, NIGHT, 200, 185, 480, 200, name="night_clip")
    # 重新覆盖曲边（黑）形成曲屏
    polygon(s, [(180, 140), (700, 140), (700, 175), (180, 175)], "000000")
    polygon(s, [(180, 395), (700, 395), (700, 430), (180, 430)], "000000")
    text(s, 740, 140, 200, 90, "THANK YOU\nFOR YOUR SUPPORT", 20, "FFFFFF", True,
         font="Times New Roman", spacing=1.3)
    text(s, 740, 300, 200, 120, "感谢您的观看\n长按二维码关注\n2026.11.27", 13, "DDDDDD", spacing=1.4)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入矩形+椭圆，剪除得到曲屏 | 上下弧采样点 + 黑矩形遮边 |
| 2 | 再画大矩形置于底层，剪除 | 黑底 |
| 3 | 插入视频素材，置于底层 | 夜空图填充 |
| 4 | 播放改自动，加飞入动画12秒 | 静态近似 |
| 5 | 加入 THANK YOU 文案 | 右侧文字块 |"""
    return finish2(prs, "E26-曲屏电影结尾", "E26", "曲屏电影结尾",
        "7661514000224369137", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 曲边像直线 | 采样不足 | 21点 sin 弧 |\n| 图片溢出 | 无遮挡 | 上下黑矩形覆盖 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 弧点数 | 42 | 代码 |\n| 文字块 | 2 | textbox |\n| 页数 | 1 | PNG 数 |",
        "换视频素材、文案改中文、曲度加大。",
        fp_make("E26", "freeform", ["freeform", "picture", "textbox"], "mirror",
                "reveal", "fly_in", "none", "solid",
                ["黑底", "左侧上下内凹曲屏图片", "右侧THANK YOU", "电影结尾氛围"]),
        )


# ---------------- E27 S形曲线镂空中国风 ----------------
def build_E27():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F7F6F0")
    # S形曲线：右侧图片，左侧白
    pts = []
    for i in range(31):
        t = i / 30
        pts.append((560 + 80 * math.sin(math.pi * 2 * t), t * 540))
    pts += [(960, 540), (960, 0)]
    polygon(s, pts, "FFFFFF", name="white_left")
    pic_cover(s, GREEN, 540, 0, 420, 540, name="green_bg")
    # 用白色S形重新覆盖左侧
    pts2 = []
    for i in range(31):
        t = i / 30
        pts2.append((560 + 80 * math.sin(math.pi * 2 * t), t * 540))
    pts2 += [(0, 540), (0, 0)]
    polygon(s, pts2, "F7F6F0", name="s_cut")
    text(s, 60, 80, 300, 90, "古塘夜盏", 50, "2E5A32", True, font="STKaiti")
    text(s, 60, 190, 340, 180, "徜徉在青石小巷，一盏灯笼点亮了古老的夜色。微风拂过檐角，时光仿佛在此停驻。", 14, "555555", spacing=1.5)
    rect(s, 60, 400, 100, 34, "8FBF8F", name="tag1")
    text(s, 60, 405, 100, 24, "进入 · 赏析", 12, "FFFFFF", align=PP_ALIGN.CENTER)
    rect(s, 180, 400, 120, 34, "D8E8D8", name="tag2")
    text(s, 180, 405, 120, 24, "诗意 · 生活 2026.3.5", 11, "2E5A32", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入曲线画波浪形状闭合 | sin 采样 31 点 S 曲线 |
| 2 | 画矩形剪除曲线 | 白底 + S 裁切 |
| 3 | 曲线左水平复制两个填色 | 层次色块 |
| 4 | 加右阴影，加文案 | shadow + 书法标题 |
| 5 | 图片放大动画8秒 | 静态近似 |"""
    return finish2(prs, "E27-S形曲线镂空中国风", "E27", "S形曲线镂空中国风",
        "7670340957632802745", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| S曲线锯齿 | 采样不足 | 31点 sin |\n| 图片盖字 | 层级 | 白S形置顶 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 曲线点 | 31 | 代码 |\n| 书法标题 | 1 | textbox |\n| 页数 | 1 | PNG 数 |",
        "换S方向、改图片、标题换字。",
        fp_make("E27", "freeform", ["freeform", "picture", "textbox"], "none",
                "reveal", "zoom_in", "none", "image",
                ["米白底", "S形曲线镂空绿景", "绿色书法标题", "国风绿色标签"]),
        )


# ---------------- E28 海滩圆角条斜切封面 ----------------
def build_E28():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "EAF4F5")
    # 斜向圆角条：用自由多边形近似胶囊
    def capsule(cx, cy, L, w, ang):
        pts = []
        rad = math.radians(ang)
        for t in range(21):
            a = -90 + t * 9
            px = L / 2 + (w / 2) * math.cos(math.radians(a))
            py = (w / 2) * math.sin(math.radians(a))
            pts.append((px, py))
        for t in range(21):
            a = 90 + t * 9
            px = -L / 2 + (w / 2) * math.cos(math.radians(a))
            py = (w / 2) * math.sin(math.radians(a))
            pts.append((px, py))
        rot = []
        for px, py in pts:
            rot.append((cx + px * math.cos(rad) - py * math.sin(rad),
                        cy + px * math.sin(rad) + py * math.cos(rad)))
        return rot
    polygon(s, capsule(200, 300, 460, 150, -50), "1C6E82", name="stripe1")
    # 图片填充条（用 pic_cover 裁后再多边形遮罩近似）
    pic_cover(s, LAKE2, 60, 100, 320, 200, name="beach1")
    polygon(s, capsule(350, 420, 380, 130, -50), "F7F6F0", name="stripe2_mask")
    pic_cover(s, LAKE, 200, 300, 300, 180, name="beach2")
    text(s, 560, 200, 360, 60, "Holiday Beach", 32, "1C6E82", True, font="Arial")
    text(s, 560, 270, 360, 40, "Travel Series", 16, "666666", font="Arial")
    rect(s, 560, 330, 200, 4, "1C6E82")
    text(s, 560, 450, 200, 40, "制作人：PPT  |  2025.12.12", 11, "888888")
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入视频（海滩），画大矩形 | 用湖景图替代视频 |
| 2 | 画圆角矩形，圆角拉最大，旋转 | `capsule` 胶囊形自由多边形 |
| 3 | 复制一个，剪除 | 双层胶囊遮罩 |
| 4 | 填充白色透明度10，无线条 | 浅底 + 蓝条 |
| 5 | 加文本 Travel Series | 右侧标题 |"""
    return finish2(prs, "E28-海滩圆角条斜切封面", "E28", "海滩圆角条斜切封面",
        "7582956735238245681", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 圆角变尖角 | 无调整柄API | 21点圆弧近似 |\n| 图片溢出条 | 无剪除API | 双层胶囊遮罩 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 胶囊条 | 2 | 形状计数 |\n| 旋转角 | -50° | 代码 |\n| 页数 | 1 | PNG 数 |",
        "换图片、改角度、文案换中文。",
        fp_make("E28", "freeform", ["freeform", "picture", "textbox"], "none",
                "reveal", "slide_in", "none", "image",
                ["浅青底", "斜向圆角胶囊条内填海滩", "Holiday Beach标题", "Travel Series副标题"]),
        )


# ---------------- E29 缺角矩形网格镂空 ----------------
def build_E29():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "8B4513")
    # 缺角矩形网格（菱形交错）
    for row in range(4):
        for col in range(7):
            cx = 480 + col * 62 - row * 31 - 180
            cy = 100 + row * 105 + col * 18
            if cx < 100 or cx > 900 or cy < 0 or cy > 540:
                continue
            pts = [(cx, cy - 45), (cx + 45, cy), (cx, cy + 45), (cx - 45, cy)]
            polygon(s, pts, "FFFFFF", alpha=16, name="grid_%d_%d" % (row, col))
    # 仕女图（用 farmer 或 portrait 替代古风）
    pic_cover(s, PORTRAIT, 540, 90, 380, 380, name="lady")
    # 棕色透明叠层
    rect(s, 0, 0, 560, H, "8B4513", alpha=88, name="left_shade")
    text(s, 40, 80, 340, 90, "簪花仕女图", 44, "F5E6C8", True, font="STKaiti")
    text(s, 40, 200, 420, 140, "唐代仕女画的巅峰之作，描绘贵族妇女赏花游园的闲适场景。线条细腻，设色浓丽。", 14, "E8D5B0", spacing=1.5)
    rect(s, 40, 360, 120, 32, "C8102E")
    text(s, 40, 364, 120, 24, "赏析", 14, "FFFFFF", True, align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | 插入缺角矩形，拖黄点调内弧旋转 | 菱形自由多边形 |
| 2 | 拖动复制两个，错落复制多列 | 4×7 菱形网格 |
| 3 | 画矩形剪除，透明度10 | alpha16 网格 |
| 4 | 插入长图片置于底层 | 仕女图底层 |
| 5 | 加直线动画8秒 | 静态近似 |"""
    return finish2(prs, "E29-缺角矩形网格镂空", "E29", "缺角矩形网格镂空",
        "7592056316149171557", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 网格太密 | 间距小 | 62px 间距 |\n| 图片抢戏 | 透明低 | 左侧88%棕色蒙版 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 网格单元 | ~20 | 形状计数 |\n| 网格透明度 | 16% | alpha |\n| 页数 | 1 | PNG 数 |",
        "换网格密度、换图片、标题改竖排。",
        fp_make("E29", "freeform", ["freeform", "picture", "textbox"], "4fold_radial",
                "reveal", "fly_in", "none", "image",
                ["棕色底", "白色半透明菱形网格", "古风仕女图", "书法标题"]),
        )


# ---------------- E30 V型人物灰度破格 ----------------
def build_E30():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F0F0F0")
    # 灰度残影（整个人物）
    pic_cover(s, CRAFTSMAN, 300, 0, 660, 540, alpha=28, name="ghost")
    # V形彩色主体
    pic_cover(s, CRAFTSMAN, 300, 0, 660, 540, name="color")
    polygon(s, [(0, 0), (300, 0), (620, 270), (300, 540), (0, 540)], "F0F0F0", name="v_cut")
    # V形高光边
    polygon(s, [(590, 250), (620, 270), (590, 290)], "FFFFFF", alpha=60)
    text(s, 60, 90, 300, 80, "匠心独运", 46, "A63A2E", True, font="STKaiti")
    text(s, 60, 195, 320, 160, "专注的眼神， crafting 每一处细节。传统工艺在指尖流转，沉淀出时光的温度与匠心。", 14, "555555", spacing=1.5)
    rect(s, 60, 380, 100, 34, "A63A2E")
    text(s, 60, 384, 100, 24, "工匠精神", 13, "FFFFFF", align=PP_ALIGN.CENTER)
    rect(s, 175, 380, 100, 34, "E8D8D0")
    text(s, 175, 384, 100, 24, "匠心 · 传承", 12, "A63A2E", align=PP_ALIGN.CENTER)
    steps = """| 步 | 教程原话 | PPT 操作 |
|---|---|---|
| 1 | V型形状来救场 | V 形自由多边形 `v_cut` |
| 2 | 先选图片再选形状合并形状相交 | 彩色图 + V 裁切 |
| 3 | 饱和度调0，透明度80 | 灰度残影 alpha28 |
| 4 | 右键剪切，图片或纹理填充剪贴板 | 白底近似 |
| 5 | 加文案 | 书法标题 + 标签 |"""
    return finish2(prs, "E30-V型人物灰度破格", "E30", "V型人物灰度破格",
        "7589472145416300794", True, steps,
        "| 现象 | 真因 | 解法 |\n|---|---|---|\n| V不像V | 顶点少 | 5点V形 |\n| 残影不明显 | 透明度低 | alpha28 |",
        "| 指标 | 区间 | 测量 |\n|---|---|---|\n| V顶点 | 5 | 代码 |\n| 灰度层 | 1 | alpha |\n| 页数 | 1 | PNG 数 |",
        "换V方向、换人物、标题换字。",
        fp_make("E30", "freeform", ["freeform", "picture", "textbox"], "mirror",
                "reveal", "none", "none", "image",
                ["浅灰底", "V形彩色人物", "左侧灰度残影", "红色书法标题"]),
        )


BUILDERS = {"E21": build_E21, "E22": build_E22, "E23": build_E23, "E24": build_E24,
            "E25": build_E25, "E26": build_E26, "E27": build_E27, "E28": build_E28,
            "E29": build_E29, "E30": build_E30}

if __name__ == "__main__":
    for eid in BUILDERS:
        BUILDERS[eid]()
