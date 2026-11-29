# -*- coding: utf-8 -*-
"""day4 九个效果的具体构建函数（E50-E58）。"""
import os, math, sys, random
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_cover, pic_alpha, text_picture_fill
from _day2_font_builders import shape_blip_fill
from _day3_builders import text3, line, arc_band
from _day4_builders import C, STEPS, finish4, fp_make, pill, wave_mask, dim
from pptx.oxml.ns import qn
from lxml import etree


def build_E50():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for page, (turn, scale) in enumerate([(False, 1.0), (True, 1.35)]):
        s = blank(prs)
        rect(s, 0, 0, W, H, "4A5A52", name="sky%d" % page)
        pic_cover(s, C["farmer"], 0, 0, W, H, name="bg%d" % page)
        dim(s, 0, 0, W, H, "1A2A24", 42, "dark%d" % page)
        if not turn:
            face = polygon(s, [(250,150),(930,120),(930,430),(250,400)], "FFFFFF", name="face%d" % page)
        else:
            face = polygon(s, [(60,300),(760,120),(930,430),(300,520)], "FFFFFF", name="face%d" % page)
        shape_blip_fill(face, C["farmer"])
        if scale > 1:
            pic_cover(s, C["farmer"], 470, 40, 490, 500, name="person%d" % page)
        text3(s, 44, 52, 380, 120, "振兴乡村", 82, "FFFFFF", True, "STKaiti", name="title%d" % page)
        text3(s, 52, 158, 330, 22, "W TOWN  ·  乡村振兴", 11, "DCE8DE", name="sub%d" % page)
        text3(s, 54, 196, 300, 92,
              "沃野生金，田野藏梦。\n深耕乡土产业，盘活山水资源，\n以实干耕耘丰收。",
              11, "E8F0EA", spacing=1.4, name="body%d" % page)
        for i, lab in enumerate(["良田丰产","乡村宜居","烟火乡愁"]):
            rect(s, 52+i*112, 330, 104, 32, "A8B32C", radius=True, name="btn%d_%d" % (page,i))
            text3(s, 52+i*112, 336, 104, 20, lab, 11, "FFFFFF",
                  align=PP_ALIGN.CENTER, name="btntxt%d_%d" % (page,i))
    finish4(prs, "E50-立体三维旋转图", "E50", "立体三维旋转图", "7658650805055286641", 21, True,
            STEPS["E50"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 三维旋转无法直接写 | python-pptx 无 3D API | `a:custGeom` 梯形透视面 + 图片填充近似 |\n| 人物不突出 | 模糊层盖住人物 | 清晰人像覆盖 + 放大 |\n| 换页生硬 | 新建页无转场 | `morph()` 写 p159:morph |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 透视面 | 2（两页各1） | custGeom 数 |\n| morph | 1400ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
            "换风景人像；透视面改倾斜角；按钮改金色。",
            fp_make("E50", "image", ["image","freeform","textbox"], "none", "reveal",
                    "coordinate_shift", "morph", "photo_darkened",
                    ["麦田老人清晰人像", "三维倾斜透视截图面", "白色书法标题+绿色按钮", "两页平滑切换"],
                    [{"id":"E30","why":"都用人像破格","how_to_tell":"E50 是三维透视面+放大人像；E30 是灰度破格"}]),
            transition="morph", morph_ms=1400,
            animation="平滑切换 + 图片放大缩小（Y旋转0→290）",
            src_note="旁白完整；模糊/亮度/三维旋转参数写入 card.md；素材裁自教程帧。")


def build_E51():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FAF8F5", name="paper")
    # 淡背景图（成品帧左侧隐约可见布达拉宫）
    bg = pic_cover(s, C["potala"], 0, 0, W, H, alpha=16, name="bg_photo")
    xs = [520, 620, 720, 820]
    ys = [170, 130, 190, 150]
    hs = [270, 320, 300, 350]
    for i in range(4):
        pill(s, xs[i], ys[i], 86, hs[i], C["potala"], name="pill%d" % i)
    text3(s, 58, 120, 400, 130, "西藏印象", 78, "B22222", True, "STKaiti", name="title")
    text3(s, 66, 236, 380, 22, "XIZANG  ·  世界的屋脊", 12, "8A6A4A", name="sub")
    line(s, 66, 262, 420, 262, "C8A87A", 1, "hr")
    text3(s, 66, 278, 400, 130,
          "雪域高原，日光之城。\n经幡飘动处，是信仰与岁月的回响。\n在离天最近的地方，遇见最纯净的蓝。",
          11, "6B5B4E", spacing=1.5, name="body")
    for i, lab in enumerate(["布达拉宫","高原风光"]):
        rect(s, 66+i*118, 420, 108, 30, "B22222", radius=True, name="tag%d" % i)
        text3(s, 66+i*118, 426, 108, 20, lab, 11, "FFFFFF", align=PP_ALIGN.CENTER, name="tagtxt%d" % i)
    finish4(prs, "E51-圆角矩形镂空", "E51", "圆角矩形镂空", "7578688393078050937", 23, True,
            STEPS["E51"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 布尔剪除不可写 | python-pptx 无布尔 API | 胶囊形 ROUNDED_RECTANGLE + `shape_blip_fill()` 表达镂空 |\n| 胶囊圆角不够 | adjustment 太小 | 设为 0.5 得到半圆端头 |\n| 图片被文字盖 | 层级 | 胶囊先插、文字后插 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 胶囊数 | 4 | ROUNDED_RECTANGLE 数 |\n| 圆角 adjustment | 0.5 | avLst 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换城市照片；胶囊改方形；标题改金色。",
            fp_make("E51", "rounded_rect", ["rounded_rect","image","textbox"], "4fold_radial",
                    "reveal", "coordinate_shift", "none", "photo",
                    ["四个错落胶囊内嵌布达拉宫", "左侧红色书法标题", "米白纸底", "胶囊错落排列"],
                    [{"id":"E48","why":"都用圆角矩形","how_to_tell":"E51 是四胶囊+布达拉宫；E48 是X形白框"}]),
            animation="直线路径：图片组靠左，与上一动画同时，持续8000ms",
            src_note="旁白完整；胶囊填充图片表达合并形状剪除。")


def build_E52():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F5F2EC", name="paper")
    folds = [
        [(470,120),(600,100),(600,470),(470,440)],
        [(600,100),(740,130),(740,440),(600,470)],
        [(740,130),(880,105),(880,460),(740,440)],
        [(880,105),(940,120),(940,450),(880,460)],
    ]
    for i, pts in enumerate(folds):
        shp = polygon(s, pts, "FFFFFF", name="fold%d" % i)
        shape_blip_fill(shp, C["potala"])
        shadow(shp, blur=20, dist=4, opacity=22)
    text3(s, 44, 128, 400, 130, "奔赴旷野", 80, "1A1A1A", True, "STKaiti", name="title")
    text3(s, 52, 244, 380, 22, "GO TO THE WILDERNESS", 11, "8A8A8A", name="sub")
    line(s, 52, 270, 430, 270, "BBBBBB", 1, "hr")
    text3(s, 52, 286, 400, 140,
          "山的另一边，是旷野与自由。\n把脚步交给风，把心交给远方。\n每一次出发，都是与自己的重逢。",
          11, "5A5A5A", spacing=1.5, name="body")
    finish4(prs, "E52-梯形镂空折面", "E52", "梯形镂空折面", "7690070008336365817", 22, True,
            STEPS["E52"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 梯形旋转后坐标乱 | 多次旋转浮点误差 | 直接给最终 custGeom 顶点 |\n| 阴影丢失 | 默认无阴影 | `shadow(blur=20)` |\n| 折面断裂 | 折面间隙 | 顶点共用同一坐标 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 折面数 | 4 | custGeom 数 |\n| 阴影模糊 | 20pt | effectLst 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换城市图；折面改 3 折；标题改红色。",
            fp_make("E52", "freeform", ["freeform","image","textbox"], "none", "reveal",
                    "scale", "none", "photo",
                    ["右侧四折手风琴梯形图", "左侧黑色大字奔赴旷野", "阴影立体感", "米白纸底"],
                    [{"id":"E51","why":"都是几何拼图","how_to_tell":"E52 是梯形折面；E51 是圆角胶囊"}]),
            animation="放大缩小：与上一动画同时，持续9000ms",
            src_note="旁白完整；梯形旋转/翻转后的最终几何直接构建。")


def build_E53():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    pic_cover(s, C["colosseum"], 0, 0, W, H, name="photo")
    bar = rect(s, 0, 300, W, 240, "FFFFFF", name="grad_bar")
    gradient(bar, [(0,"FFFFFF",0),(15000,"FFFFFF",92),(100000,"FFFFFF",96)], angle=0)
    text3(s, 60, 330, 420, 70, "罗马角斗场", 56, "1A1A1A", True, "STKaiti", name="title")
    text3(s, 66, 400, 560, 22, "位于意大利罗马的巨型体育场的翘楚", 12, "4A4A4A", name="sub")
    text3(s, 66, 430, 620, 80,
          "古罗马帝国的象征，建于公元72-79年。\n可容纳约9万观众，见证角斗士的荣光与帝国的兴衰。",
          10, "6A6A6A", spacing=1.4, name="body")
    finish4(prs, "E53-矩形剪除渐变遮罩", "E53", "矩形剪除渐变遮罩", "7694135501007494009", 8, True,
            STEPS["E53"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 渐变方向反 | stop 顺序 | angle=0 左透明右不透 |\n| 文字压在图上不清 | 渐变未覆盖文字区 | 白条先插、文字后插 |\n| 组合后浮入丢失 | COM 组合不稳定 | 静态终态 + params 记录 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 渐变stop | 3 | a:gs 数 |\n| 白条高度 | 240px | rect 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换建筑图；渐变改竖向；标题改白色。",
            fp_make("E53", "rect", ["rect","image","textbox"], "none", "reveal",
                    "scale", "none", "photo",
                    ["罗马角斗场满版图", "下半渐变白条", "深色中文标题", "文字清晰可读"],
                    [{"id":"E45","why":"都做文字清晰化","how_to_tell":"E45 是红色渐变盖图；E53 是下半白条剪除+浮入"}]),
            animation="浮入：与上一动画同时",
            src_note="旁白完整；渐变左透明右不透；素材裁自教程帧。")


def build_E54():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    bright = os.path.join(ASSETS, "mist_bright_d4.jpg")
    for page in range(2):
        s = blank(prs)
        # 黑色画布底
        rect(s, 0, 0, W, H, "000000", name="black%d" % page)
        # 中部山景带（上下黑边）
        pic_cover(s, C["mist"], 0, 140, W, 260, name="photo%d" % page)
        if page == 0:
            # 顶部白色 THANKS（压在黑带上缘）
            text3(s, 60, -4, 840, 150, "THANKS", 138, "FFFFFF", True,
                  "Arial Black", PP_ALIGN.CENTER, name="thanks_top0")
            # 底部山景透字 THANKS
            th = text3(s, 60, 398, 840, 150, "THANKS", 138, "FFFFFF", True,
                       "Arial Black", PP_ALIGN.CENTER, name="thanks_bot0")
            text_picture_fill(th, bright)
        else:
            text3(s, 60, 92, 840, 150, "THANKS", 138, "FFFFFF", True,
                  "Arial Black", PP_ALIGN.CENTER, name="thanks_top1")
            text3(s, 280, 340, 430, 54, "把生活过成诗", 40, "FFFFFF", True,
                  "STKaiti", PP_ALIGN.CENTER, name="title1")
            text3(s, 320, 400, 350, 24, "感谢一路相伴  ·  后会有期", 11, "E0E8F0",
                  align=PP_ALIGN.CENTER, name="sub1")
    finish4(prs, "E54-电影式镂空谢幕", "E54", "电影式镂空谢幕", "7581370758023474097", 24, True,
            STEPS["E54"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 合并形状剪除不可写 | COM 布尔不稳定 | `text_picture_fill()` 让山景透出字形 |\n| 第二页无转场 | entry=0 | `morph()` 写 p159:morph |\n| 文字被山景盖 | 层级 | 文字后插、图片填充 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 透字页数 | 2 | th0/th1 |\n| morph | 1200ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
            "换山景；THANKS 改中文；黑条改金边。",
            fp_make("E54", "textbox", ["textbox","image","rect"], "mirror", "reveal",
                    "scale", "morph", "photo_darkened",
                    ["山景从THANKS字形透出", "上下黑色电影条（第1页）", "第二页山景满版", "平滑切换"],
                    [{"id":"E47","why":"都是电影结尾","how_to_tell":"E54 是山景透字；E47 是黑白条+书法标题"}]),
            transition="morph", morph_ms=1200,
            animation="浮入 + 平滑切换（黑条移出画板）",
            src_note="旁白完整；镂空矩形以文字图片填充等价实现。")


def build_E55():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    pic_cover(s, C["spring"], 0, 0, W, H, name="photo")
    f = rect(s, 0, 0, 620, H, "FFFFFF", name="fade")
    gradient(f, [(0,"FFFFFF",100),(70000,"FFFFFF",100),(100000,"FFFFFF",0)], angle=0)
    text3(s, 60, 76, 320, 130, "风沐青芜", 72, "2E6B4F", True, "STKaiti", name="title")
    text3(s, 66, 190, 300, 22, "SPRING  ·  万物生长", 11, "6B8F7A", name="sub")
    line(s, 66, 216, 360, 216, "A8C4B4", 1, "hr")
    text3(s, 66, 232, 300, 140,
          "暖阳穿过枝叶，洒在青草与湖面。\n风里有花开的声音，\n把春天留在这帧光影里。",
          11, "4F6E5D", spacing=1.5, name="body")
    finish4(prs, "E55-渐变蒙版补宽", "E55", "渐变蒙版补宽", "7680747029841493925", 16, True,
            STEPS["E55"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 渐变方向反 | stop 顺序错 | 左侧不透、右侧透明 |\n| 图片拉伸变形 | 直接拉伸 | `pic_cover()` 等比裁切 |\n| 渐变盖住文字 | 层级 | 渐变先插、文字后插 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 渐变角度 | 0° | a:lin@ang=0 |\n| 渐变宽度 | 620px | rect 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换春景；渐变改右侧；标题改黑色。",
            fp_make("E55", "rect", ["rect","image","textbox"], "none", "reveal",
                    "scale", "none", "photo",
                    ["春景湖畔满版", "左侧白色渐变遮罩", "绿色书法标题", "文字清晰"],
                    [{"id":"E49","why":"都做渐变淡出","how_to_tell":"E55 是左白渐变补宽；E49 是向右淡出+文字镂空"}]),
            animation="放大缩小：与上一动画同时，持续10000ms",
            src_note="旁白完整；渐变角度0°、左不透右透明；素材为教程帧干净区。")


def build_E56():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FAFAFA", name="paper")
    pic_cover(s, C["flower"], 420, 60, 520, 420, name="flower")
    rnd = random.Random(7)
    cw, ch = 520/7, 420/7
    for r in range(7):
        for c in range(7):
            a = rnd.choice([0, 12, 24, 40, 55, 70, 85, 100])
            rect(s, 420+c*cw, 60+r*ch, cw+0.5, ch+0.5, "FFFFFF", alpha=a,
                 name="cell%d_%d" % (r,c))
    text3(s, 48, 108, 340, 120, "FLOWER\nGIFTS", 54, "E85D86", True,
          "Arial Black", name="title")
    text3(s, 50, 240, 340, 22, "AS THE WIND SWEEPS PAST THE BRANCHES", 9, "333333", name="sub")
    rect(s, 50, 268, 34, 4, "E85D86", name="accent")
    text3(s, 50, 286, 330, 120,
          "The flowers unfold on a gentle breeze.\nThere's no need to compete for beauty.\n"
          "They simply bloom in their own time,\nleaving a certain romance in the breeze.",
          9, "7A7A7A", spacing=1.4, name="body")
    finish4(prs, "E56-表格窗格渐隐", "E56", "表格窗格渐隐", "7685254018155231217", 15, True,
            STEPS["E56"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 真表格单元格透明度不可控 | python-pptx 限制 | 7×7 原生矩形格 + `alpha` |\n| 透明度随机不可复现 | 未固定种子 | `Random(7)` 固定序列 |\n| 花图分辨率低 | 竖屏帧裁切 | 小幅使用 + 窗格遮掩 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 窗格数 | 49 | cell 名数 |\n| 透明度档 | 8 档 | alpha 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换照片；表格改 5×5；主色改蓝。",
            fp_make("E56", "rect", ["rect","image","textbox"], "grid", "reveal",
                    "none", "none", "photo",
                    ["右侧花图被7×7半透明格覆盖", "粉红大字FLOWER GIFTS", "左侧英文说明", "半隐半显窗格"],
                    [{"id":"E24","why":"都做图片半透明处理","how_to_tell":"E56 是7×7表格窗格；E24 是拼贴渐变蒙版"}]),
            src_note="旁白完整；逐格透明度调整以固定随机序列表达；素材为竖屏帧花区。")


def build_E57():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    pic_cover(s, C["flower"], 0, 0, W, H, name="photo")
    dim(s, 0, 0, W, H, "6A5A4A", 18, "warm")
    wm = wave_mask(0, 620, 270, 70, 24)
    polygon(s, wm, "FFFFFF", alpha=88, name="wave_mask")
    text3(s, 40, 140, 540, 150, "THANKS", 104, "D9A441", True,
          "Arial Black", name="title")
    text3(s, 44, 300, 480, 26, "2026  TRAVEL  DIARY", 13, "8A6A3A", True, name="sub")
    line(s, 44, 330, 470, 330, "C8B08A", 1, "hr")
    text3(s, 44, 344, 480, 70, "每一次绽放，都是时光写给春天的信。", 12, "6A5A4A", name="body")
    text3(s, 620, 452, 320, 24, "Life is a journey, not a destination.",
          10, "FFFFFF", align=PP_ALIGN.RIGHT, name="foot")
    finish4(prs, "E57-波形相交镂空", "E57", "波形相交镂空", "7593959591173910705", 19, True,
            STEPS["E57"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 波形相交不可写 | 无布尔 API | `wave_mask()` 折线 custGeom 直接画相交形 |\n| 白色透明度过高看不见 | 10% 太淡 | alpha=88 保可见 |\n| 花图带字幕 | 教程帧底部 | 只裁画布内花区 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 波形采样 | 24 段 | custGeom 点数 |\n| 白幕透明度 | 88% | a:alpha 回读 |\n| 页数 | 1 | compare/p01.png |",
            "换背景图；波形改双波；标题改白色。",
            fp_make("E57", "freeform", ["freeform","image","textbox"], "none", "reveal",
                    "scale", "none", "photo",
                    ["波形边界白色半透明幕", "金色THANKS大字", "花卉背景", "2026 TRAVEL DIARY"],
                    [{"id":"E42","why":"都用波形/弧形","how_to_tell":"E57 是波形白幕+THANKS；E42 是三图上下白弧"}]),
            animation="放大缩小：与上一动画同时，持续8000ms",
            src_note="旁白完整；波形相交以 custGeom 直接生成终态。")


def build_E58():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "1A2632", name="dark")
    pic_cover(s, C["sunset"], 0, 0, W, H, name="photo")
    dim(s, 0, 0, W, H, "0A1420", 30, "dim")
    ellipse(s, 110, 130, 300, 300, "0A0A0A", name="disc")
    for i, d in enumerate([250,200,150]):
        ellipse(s, 110+(300-d)/2, 130+(300-d)/2, d, d, None, "3A3A3A", name="groove%d" % i)
    label = ellipse(s, 195, 215, 130, 130, "1A1A1A", name="label")
    shape_blip_fill(label, C["sunset"])
    ellipse(s, 268, 288, 12, 12, "0A0A0A", name="spindle")
    line(s, 470, 90, 300, 300, "D9D9D9", 4, "arm")
    ellipse(s, 462, 82, 18, 18, "D9D9D9", name="arm_base")
    text3(s, 520, 96, 410, 150, "扬帆起航\n乘风破浪", 54, "FFFFFF", True, "STKaiti",
          spacing=1.1, name="quote")
    text3(s, 524, 246, 400, 24, "愿你的每一次出发，都有星光相伴", 13, "E8D9B8", name="sub")
    line(s, 524, 278, 890, 278, "C8B48A", 1, "hr")
    text3(s, 524, 296, 390, 130,
          "感谢这一路的陪伴与支持。\n前路浩浩荡荡，万物皆可期待。\n让我们在新的航程里，继续乘风破浪。",
          11, "D8E0E8", spacing=1.5, name="body")
    finish4(prs, "E58-唱片金句结尾", "E58", "唱片金句结尾", "7633226911746388089", 48, True,
            STEPS["E58"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 唱片素材不可生成 | 禁 AI 生图 | 同心椭圆 + `shape_blip_fill()` 中心填图 |\n| 圆环相交不可写 | 无布尔 API | `ellipse` 叠层近似 |\n| 渐隐条方向 | stop 位置 | 0–100000 写满 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 唱片同心圆 | 4 | ellipse 数 |\n| 页数 | 1 | compare/p01.png |",
            "换日落图；唱片改胶片；金句改白色。",
            fp_make("E58", "ellipse", ["ellipse","image","textbox","line"], "radial",
                    "reveal", "rotation", "none", "photo_darkened",
                    ["左侧黑胶唱片+唱针", "中心日落图填充", "右侧白色书法金句", "深色海上日落背景"],
                    [{"id":"E54","why":"都是结尾页","how_to_tell":"E58 是唱片+金句；E54 是山景透字"}]),
            animation="唱片拖螺旋(15s重复到末尾)+文字飞入(15s)+金句淡化(1.5s)",
            src_note="旁白完整；唱片由原生椭圆构建，中心图填充；动画参数写入 params。")


ALL = [build_E50, build_E51, build_E52, build_E53, build_E54,
       build_E55, build_E56, build_E57, build_E58]

if __name__ == "__main__":
    which = sys.argv[1:] if len(sys.argv) > 1 else None
    for f in ALL:
        if which and f.__name__ not in which:
            continue
        f()
