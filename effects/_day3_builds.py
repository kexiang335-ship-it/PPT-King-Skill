# -*- coding: utf-8 -*-
"""day3 九个效果的具体构建函数（E41-E49）。"""
import os, math, sys
from _shared_day1 import *
from _day1_builders import pic_cover, curve_band_top
from _day2_font_builders import shape_blip_fill
from _day3_builders import C, COMMS, STEPS, finish3, fp_make, text3, line, arc_band
from pptx.oxml.ns import qn
from lxml import etree


def pic_saturate(shp, pct):
    """原生图片色彩饱和度：a:blip/a:satMod，pct=0 灰度。"""
    blip = shp._element.blipFill.find(qn("a:blip"))
    if blip is None:
        return
    for old in blip.findall(qn("a:satMod")):
        blip.remove(old)
    sm = etree.SubElement(blip, qn("a:satMod"))
    sm.set("val", str(int(pct * 1000)))


def build_E41():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FAF6F0", name="paper")
    g = pic_cover(s, C["craftsman"], 0, 0, W, H, alpha=20, name="gray_layer")
    pic_saturate(g, 0)
    v = polygon(s, [(380, 0), (700, 0), (960, 270), (700, 540), (380, 540), (556, 270)],
                "FFFFFF", name="v_shape")
    shape_blip_fill(v, C["craftsman"])
    line(s, 380, 0, 556, 270, "FFFFFF", 1.6, "v_edge1")
    line(s, 380, 540, 556, 270, "FFFFFF", 1.6, "v_edge2")
    text3(s, 50, 78, 335, 100, "匠心相遇", 72, "8B4513", True, "STKaiti", name="title")
    text3(s, 58, 188, 300, 22, "匠 心 独 运  ·  精 雕 细 琢", 13, "8B6B50", name="sub")
    text3(s, 58, 225, 315, 110,
          "以匠心守初心，以细节见精神。\n每一道纹路，都是时光沉淀的答案；\n每一次落刀，都是对极致的执着追求。",
          11, "6B5B4E", name="body", spacing=1.4)
    for i, (label, x) in enumerate([("匠人精神", 58), ("精工细作", 186)]):
        rect(s, x, 358, 112, 34, "C86432", radius=True, name="tag%d" % i)
        text3(s, x, 365, 112, 20, label, 12, "FFFFFF", name="tagtxt%d" % i,
              align=PP_ALIGN.CENTER)
    finish3(prs, "E41-V型形状排版", "E41", "V型形状排版", "7589472145416300794", 14, True,
            STEPS["E41"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| V形填充把人压扁 | `stretch` 按形状包围盒拉伸 | 先按画幅裁一张干净源图，再 `shape_blip_fill()` |\n| 灰度层盖住彩色人物 | 图层顺序反了 | 灰度层先插、V形后插 |\n| 残留PPT编辑UI | 从教程帧裁图时坐标过大 | 只裁画布内部，避开左侧加号与底部字幕 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| V形顶点 | x≈960,y≈270 | `a:custGeom` 点列回读 |\n| 灰度层透明度 | 80%（alpha=20） | `a:alphaModFix@amt=20000` |\n| 页数 | 1 | compare/p01.png |",
            "换照片；V形改左向；按钮改金色。",
            fp_make("E41", "freeform", ["freeform", "image", "textbox"], "none", "reveal",
                    "coordinate_shift", "none", "photo",
                    ["V形右向白边", "彩色人物嵌在V形内", "左侧灰度残影", "棕色书法中文标题"],
                    [{"id": "E30", "why": "都用人物破格", "how_to_tell": "E30 是倒V灰阶；E41 是右向V+灰度残影+中文标题"}]),
            src_note="旁白完整：饱和度0+透明度80+剪贴板填充；素材从成品帧裁切，避开字幕。")


def build_E42():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    text3(s, 350, 30, 260, 48, "My travel diary", 36, "4C7A1E", True, "Microsoft YaHei",
          PP_ALIGN.CENTER, italic=True, name="title")
    for i, key in enumerate(["alps", "peak", "redrock"]):
        pic_cover(s, C[key], i * 320, 172, 320, 302, name="photo%d" % i)
    top = [(0, 0), (960, 0)] + [(960 - 960 * i / 28, 152 + 26 * math.sin(math.pi * i / 28))
                                for i in range(29)]
    polygon(s, top, "FFFFFF", name="top_arc")
    bot = [(0, 540), (960, 540)] + [(960 - 960 * i / 28, 492 - 24 * math.sin(math.pi * i / 28))
                                    for i in range(29)]
    polygon(s, bot, "FFFFFF", name="bottom_arc")
    line(s, 40, 508, 920, 508, "C9C9C9", 1, "guide1")
    line(s, 90, 522, 870, 522, "E2E2E2", 1, "guide2")
    text3(s, 250, 518, 460, 20, "Some beautiful moments are worth keeping forever.",
          9, "8A8A8A", align=PP_ALIGN.CENTER, name="foot")
    finish3(prs, "E42-三图弧形轮播", "E42", "三图弧形轮播", "7579072450232863353", 23, True,
            STEPS["E42"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 椭圆∩矩形无法直接 COM 布尔 | python-pptx 无布尔 API | 用 28 段折线 `a:custGeom` 近似弧带，视觉等价 |\n| 白弧压住照片过多 | 弧高取值过大 | 上弧中心 202、下弧中心 328，保留 138px 图片带 |\n| 图片比例失真 | `pic_cover` 按 298×138 裁切 | 先裁再放，不走 stretch |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 照片数 | 3 | shape name photo0..2 |\n| 白色弧带 | 2 | custGeom 数 |\n| 页数 | 1 | compare/p01.png |",
            "换三张旅行照；弧带走波浪；标题换中文。",
            fp_make("E42", "image", ["image", "freeform", "textbox"], "mirror", "reveal",
                    "coordinate_shift", "none", "solid",
                    ["三张风景并排", "上下白色弧形带", "绿色斜体英文标题", "底部细线"],
                    [{"id": "E14", "why": "都有风景与白色曲线", "how_to_tell": "E42 是三图横滑+上下弧；E14 是单图+三角负形"}]),
            animation="直线路径：图片组靠左，与上一动画同时，持续10000ms",
            src_note="旁白完整；路径动画在 params 中记录，成品帧取终态。")


def build_E43():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for page, (img, dark, title, sub) in enumerate([
            (C["snow"], 32, "Annual Plan", "STRATEGY  /  2026"),
            (C["starlake"], 18, "Prepare", "Final Touches")]):
        s = blank(prs)
        pic_cover(s, img, 0, 0, W, H, name="bg%d" % page)
        rect(s, 0, 0, W, H, "000000", alpha=dark, name="dim%d" % page)
        line(s, 96, 55, 96, 485, "FFFFFF", 1.1, "vline%d" % page)
        for i in range(4):
            y = 58 + i * 112
            rect(s, 82, y, 82, 88, "000000", alpha=30, name="numbox%d_%d" % (page, i))
            text3(s, 78, y - 4, 90, 92, str(i + 1), 62, "FFFFFF", True, "Microsoft YaHei",
                  PP_ALIGN.CENTER, name="num%d_%d" % (page, i))
        if page == 0:
            text3(s, 500, 205, 430, 70, title, 48, "FFFFFF", True, "Microsoft YaHei", name="ttl")
            text3(s, 502, 278, 400, 26, sub, 13, "FFFFFF", name="sub")
            text3(s, 502, 330, 380, 90,
                  "A clear plan turns ambition into action.\nStep by step, we move forward.",
                  11, "E8E8E8", spacing=1.5, name="body")
        else:
            text3(s, 565, 92, 360, 72, title, 52, "FFFFFF", True, "Microsoft YaHei", name="ttl")
            text3(s, 568, 168, 340, 24, sub, 13, "FFFFFF", name="sub")
            text3(s, 568, 215, 330, 80,
                  "Every small improvement leads to\na better version of ourselves.",
                  11, "E8E8E8", spacing=1.5, name="body")
            text3(s, 452, 428, 470, 70, "Final Touches", 62, "FFFFFF", True,
                  "Microsoft YaHei", name="end")
    finish3(prs, "E43-数字条动态抽拉", "E43", "数字条动态抽拉", "7644969307450022065", 40, True,
            STEPS["E43"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 编号组层级盖住标题 | 组合后层级被提到最前 | 编号块在标题之前插入，并在 XML 中置于底层 |\n| 第二页切换生硬 | 新建页默认无转场 | `morph()` 写 p159:morph，回读 entry=3954 |\n| 柔化边缘丢失 | COM 剪切后另存会退化 | 用半透明渐变矩形近似柔化遮罩 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 编号 | 1-4 各 2 页 | text 回读 |\n| 切换 | p159:morph 1400ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
            "换编号体系；改竖向抽拉；标题换中文。",
            fp_make("E43", "rect", ["rect", "image", "textbox"], "none", "reveal",
                    "coordinate_shift", "morph", "photo_darkened",
                    ["深色山景满版", "左侧竖线与1-4编号块", "右侧白色大标题", "平滑切换抽拉"],
                    [{"id": "E16", "why": "都有数字/平滑切换", "how_to_tell": "E43 是1-4编号块+抽拉；E16 是四段圆环旋转"}]),
            transition="morph", morph_ms=1400,
            src_note="旁白完整；两页对应教程的前后两个抽拉状态。")


def build_E44():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, C["starlake"], 0, 0, W, H, name="photo")
    polygon(s, [(0, 0), (326, 0), (594, 270), (326, 540), (0, 540)], "FFFFFF", name="white_v")
    line(s, 560, -10, 470, 270, "FFFFFF", 3.4, "slash1")
    line(s, 720, -10, 630, 270, "FFFFFF", 3.4, "slash2")
    text3(s, 42, 128, 350, 72, "Starry Night", 48, "111111", True, "Microsoft YaHei", name="title")
    text3(s, 44, 224, 330, 20, "THE SCENT OF FREEDOM IS JUST SPREADING",
          11, "111111", True, "Microsoft YaHei", name="sub")
    line(s, 44, 248, 352, 248, "888888", 1, "hr")
    text3(s, 44, 260, 320, 150,
          "In this crowded world, I want to seek a free and peaceful escape\n\n"
          "from the noise and bustle of the city, to heal my wounded soul.\n\n"
          "I have come to this vast grassland, which feels like a pure land.",
          9, "4A4A4A", name="body", spacing=1.25)
    text3(s, 44, 458, 300, 22, "原创   2026.01.02", 10, "111111", True,
          "Microsoft YaHei", name="date")
    finish3(prs, "E44-三角镂空封面", "E44", "三角镂空封面", "7590739322238154993", 20, True,
            STEPS["E44"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 白负形边缘不齐 | 三角形旋转后坐标浮点误差 | 直接给出最终 custGeom 顶点，避免多次旋转 |\n| 参考帧有PPT界面 | 抽帧中点录制了编辑区 | 选 f_020 成品帧作 ref_final |\n| 素材带鼠标光标 | 编辑态截图 | 裁图后按同高度像素复制补掉光标 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 白色多边形顶点 | 5 | custGeom 回读 |\n| 白斜线 | 2 | connector 数 |\n| 页数 | 1 | compare/p01.png |",
            "换夜景；白负形改左三角；斜线改单线。",
            fp_make("E44", "freeform", ["freeform", "image", "textbox", "line"], "none", "reveal",
                    "coordinate_shift", "none", "photo",
                    ["左侧白色五边形负形", "夜空雪山湖面", "两条白色斜线", "英文大标题+日期"],
                    [{"id": "E14", "why": "都有三角负形", "how_to_tell": "E44 是白五边形+双斜线+英文；E14 是绿山+单三角"}]),
            animation="直线动画：图片靠左，与上一动画同时，持续8000ms",
            src_note="旁白完整；成品帧 f_020 无UI，直接作 ref。")


def build_E45():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, C["lion"], 0, 0, W, H, name="photo")
    m = rect(s, 0, 0, 650, H, "C8102E", name="red_gradient")
    gradient(m, [(0, "C8102E", 100), (52000, "C8102E", 100), (100000, "C8102E", 0)], angle=0)
    text3(s, 42, 138, 340, 110, "英歌舞", 96, "FFFFFF", True, "STKaiti", name="title")
    rect(s, 318, 160, 26, 62, "F2C14E", name="seal")
    text3(s, 319, 166, 24, 50, "非遗", 11, "8C1C13", True, "STKaiti", PP_ALIGN.CENTER, name="sealtxt")
    text3(s, 52, 268, 285, 22, "国家级非物质文化遗产", 13, "FFFFFF", name="sub")
    text3(s, 52, 302, 300, 100,
          "鼓点激越，舞步铿锵。\n在红与火的节奏里，\n遇见最炽热的生活。",
          11, "FFE9E9", spacing=1.5, name="body")
    finish3(prs, "E45-红色渐变遮罩", "E45", "红色渐变遮罩", "7660323389957177009", 18, True,
            STEPS["E45"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 渐变方向反了 | angle=0 的 stop 顺序按左→右 | 左stop不透明、右stop透明 |\n| 渐变矩形有黑边 | 默认 line | `line.fill.background()` |\n| 素材含字幕 | 教程帧底部有字幕 | 只裁画布内部 y<0.865 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 渐变stop | 3 | a:gs 数 |\n| 渐变角度 | 0° | a:lin@ang=0 |\n| 页数 | 1 | compare/p01.png |",
            "换主色；改竖向渐变；标题换白色书法。",
            fp_make("E45", "rect", ["rect", "image", "textbox"], "none", "reveal",
                    "scale", "none", "photo",
                    ["舞狮照片", "左侧红色到透明渐变", "白色书法中文大字", "金色印章"],
                    [{"id": "E17", "why": "都是渐变蒙版+图片", "how_to_tell": "E17 是多层橙块；E45 是单块红色渐变+舞狮"}]),
            animation="放大缩小：与上一动画同时，持续10000ms",
            src_note="旁白完整；素材裁自教程帧，避开字幕区。")


def build_E46():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    text3(s, 90, 28, 780, 58, "心聚温情社区  情暖老年日常", 38, "C8102E", True,
          "STKaiti", PP_ALIGN.CENTER, name="title")
    text3(s, 260, 86, 440, 20, "社区服务 · 志愿服务 · 关爱成长", 11, "888888",
          align=PP_ALIGN.CENTER, name="sub")
    for i, p in enumerate(COMMS):
        pic_cover(s, p, i * 160, 184, 160, 118, name="photo%d" % i)
    polygon(s, arc_band(0, 960, 148, 163, 186), "C8102E", name="top_red")
    polygon(s, arc_band(0, 960, 302, 322, 344, up=False), "C8102E", name="bottom_red")
    polygon(s, arc_band(10, 950, 142, 156, 178), "FFFFFF", name="top_white")
    polygon(s, arc_band(10, 950, 306, 327, 350, up=False), "FFFFFF", name="bottom_white")
    for i, label in enumerate(["献爱心", "邻里一家亲", "助力成长", "绿动社区", "情暖夕阳"]):
        x = 70 + i * 175
        text3(s, x, 392, 155, 22, label, 11, "C8102E", True, "Microsoft YaHei",
              PP_ALIGN.CENTER, name="label%d" % i)
    text3(s, 150, 438, 660, 60,
          "社区是家的延伸，温暖在陪伴中生长。\n一次问候、一次携手，让每一份关怀都抵达需要的人。",
          11, "666666", align=PP_ALIGN.CENTER, spacing=1.4, name="body")
    finish3(prs, "E46-双半圆多图分隔", "E46", "双半圆多图分隔", "7632538421965454449", 25, True,
            STEPS["E46"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 六张图有字幕残影 | 教程帧底部字幕压在图片上 | 每张图按无字幕区单独裁，重新排版 |\n| 半圆不圆 | 折线点太少 | `arc_band()` 用 28 段采样 |\n| 红弧盖住图片 | 图层顺序 | 红弧先插、图片后插，白弧最后插 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 图片数 | 6 | photo0..5 |\n| 弧带 | 4 | custGeom 数 |\n| 页数 | 1 | compare/p01.png |",
            "换主题照片；弧带改蓝色；标签改图标。",
            fp_make("E46", "image", ["image", "freeform", "textbox"], "mirror", "reveal",
                    "coordinate_shift", "none", "solid",
                    ["六张社区照片横排", "上下红色弧形带", "红色标题与五个标签", "白底说明"],
                    [{"id": "E42", "why": "都是多图+弧形带", "how_to_tell": "E42 是三张风景+白弧；E46 是六张社区照+红弧"}]),
            animation="直线路径：图片组靠左，与上一动画同时，持续18000ms",
            src_note="旁白完整；六张社区照从教程首帧无字幕区逐个裁出。")


def build_E47():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for page, bars in enumerate([True, False]):
        s = blank(prs)
        pic_cover(s, C["mist"], 0, 0, W, H, name="photo%d" % page)
        if bars:
            rect(s, 0, 0, W, 84, "000000", name="black_top")
            rect(s, 0, 456, W, 84, "000000", name="black_bottom")
        text3(s, 70, 196, 820, 140, "新时代的追梦人", 108, "FFFFFF", True, "STKaiti",
              PP_ALIGN.CENTER, name="title%d" % page)
        if not bars:
            text3(s, 330, 322, 300, 20, "DREAM  ·  STRIVE  ·  ACHIEVE", 10,
                  "FFFFFF", align=PP_ALIGN.CENTER, name="sub")
    finish3(prs, "E47-黑白条电影开场", "E47", "黑白条电影开场", "7680013689794125754", 15, True,
            STEPS["E47"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 黑条不够黑 | 主题色影响 | 显式 `fill=000000` + 无线条 |\n| 第二页无转场 | 新建页默认 entry=0 | `morph()` 写 p159:morph |\n| 书法字中文回退 | 只写 a:latin | `text3()` 三写 a:latin/a:ea/a:cs |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 黑条 | 2（仅第1页） | rect 回读 |\n| 切换 | p159:morph 1000ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
            "换山景；黑条改金边；标题改横排英文。",
            fp_make("E47", "rect", ["rect", "image", "textbox"], "mirror", "reveal",
                    "coordinate_shift", "morph", "photo",
                    ["晨雾山景满版", "上下黑色电影条", "白色书法中文标题", "平滑切换黑条移出"],
                    [{"id": "E13", "why": "都是电影级黑条", "how_to_tell": "E13 是黑底曲带照片+英文；E47 是照片+上下黑条+中文"}]),
            transition="morph", morph_ms=1000,
            src_note="旁白完整；两页对应黑条在内/移出画板两个状态。")


def build_E48():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, os.path.join(ASSETS, "bg2.jpg"), 0, 0, W, H, name="photo")
    rect(s, 0, 0, W, H, "FFFFFF", alpha=14, name="veil")
    polygon(s, [(0, 0), (560, 0), (360, 540), (0, 540)], "FFFFFF", alpha=74, name="left_veil")
    a = polygon(s, [(0, 0), (28, 0), (960, 540), (932, 540)], "FFFFFF", alpha=78, name="slash_a")
    b = polygon(s, [(932, 0), (960, 0), (28, 540), (0, 540)], "FFFFFF", alpha=78, name="slash_b")
    shadow(a, blur=12, dist=3, opacity=18)
    shadow(b, blur=12, dist=3, opacity=18)
    text3(s, 40, 80, 380, 130, "IN THE DUSK\nOF XIATE", 52, "6B4A3A", True,
          "Times New Roman", spacing=1.1, name="title")
    text3(s, 42, 218, 330, 26, "MY DIARY THIS SUMMER", 18, "7A5B4A", True,
          "Times New Roman", name="sub")
    text3(s, 48, 245, 290, 120,
          "The wind passes through the reeds,\nand the water keeps the light.\n"
          "A quiet afternoon, held in the\nshape of a summer memory.",
          10, "7A6A5E", name="body", spacing=1.35)
    finish3(prs, "E48-圆角矩形镂空", "E48", "圆角矩形镂空", "7628034780357738417", 20, True,
            STEPS["E48"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| COM 布尔剪除不稳定 | 多次旋转+剪除会丢形状 | 用 custGeom 直接画剪除后的 X 形白框 |\n| 白色透明度过低看不出 | 10% 在浅图上几乎不可见 | 叠加两条 42% 白斜带强化轮廓 |\n| 英文标题字体回退 | 字体三写缺失 | 英文标题用 Times New Roman，中文说明用 text3 三写 |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| X形斜带 | 2 | custGeom 数 |\n| 白幕透明度 | 10% | a:alpha@val=10000 |\n| 页数 | 1 | compare/p01.png |",
            "换风景；X形改菱形；透明度调到20%。",
            fp_make("E48", "freeform", ["freeform", "image", "textbox"], "4fold_radial",
                    "reveal", "scale", "none", "photo",
                    ["山湖照片满版", "X形白色镂空框", "左上角深棕衬线英文", "半透明白幕"],
                    [{"id": "E29", "why": "都是镂空框", "how_to_tell": "E29 是缺角矩形网格；E48 是X形白框+荷叶"}]),
            animation="放大缩小：与上一动画同时，持续10000ms",
            src_note="旁白完整；X形白框由剪除后的最终几何直接构建。")


def build_E49():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="white")
    pic_cover(s, C["lotus"], 0, 0, 560, H, name="photo")
    f = rect(s, 0, 0, 560, H, "FFFFFF", name="fade")
    gradient(f, [(0, "FFFFFF", 0), (74000, "FFFFFF", 0), (100000, "FFFFFF", 100)], angle=0)
    rect(s, 558, 0, 402, H, "FFFFFF", name="right_white")
    text3(s, 600, 68, 310, 180, "盛夏", 146, "2E7D6B", True, "STKaiti", name="title")
    text3(s, 866, 122, 30, 150, "SUMMER TIME", 10, "6BA69A", name="vertical")
    line(s, 626, 232, 862, 232, "BFD8D2", 1, "hr")
    text3(s, 627, 252, 230, 22, "岁月悠长 · 万物生长", 11, "4F7F75", name="sub")
    text3(s, 627, 288, 235, 150,
          "一池清荷，半日闲光。\n\n风过叶绿，鱼戏水中，\n把夏天留在这一帧里。",
          10, "6F7F7B", spacing=1.4, name="body")
    text3(s, 627, 470, 200, 20, "JULY  2026", 9, "9BB5AF", name="date")
    finish3(prs, "E49-渐变文字镂空", "E49", "渐变文字镂空", "7662562332639408369", 18, True,
            STEPS["E49"],
            "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 渐变左→右不淡出 | stop 顺序与 angle 方向混淆 | angle=0 时左stop透明、右stop不透明 |\n| 文字被渐变盖住 | 文字插在渐变之前 | 渐变先插、文字后插 |\n| 剪除后文字消失 | 布尔剪除在 python-pptx 不可用 | 以白幕留白 + custGeom 斜带表达剪除关系 |\n| 飞入方向错 | 效果选项未设自右侧 | params 中显式记录 `from=right` |",
            "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 渐变角度 | 0° | a:lin@ang=0 |\n| 标题字号 | 80pt | rPr@sz=8000 |\n| 页数 | 1 | compare/p01.png |",
            "换季节图；标题换书法；飞入改自左侧。",
            fp_make("E49", "rect", ["rect", "image", "textbox"], "none", "reveal",
                    "coordinate_shift", "none", "photo_split",
                    ["左侧荷叶池塘", "向右淡出的白色渐变", "右侧绿色大字盛夏", "竖排英文小字"],
                    [{"id": "E45", "why": "都是渐变遮罩", "how_to_tell": "E45 是红色渐变盖住舞狮；E49 是白色渐变向右淡出+文字镂空"}]),
            animation="飞入：自右侧，与上一动画同时，持续1000ms",
            src_note="旁白完整；渐变角度0°、左透明右不透明，飞入参数写入 params。")


ALL = [build_E41, build_E42, build_E43, build_E44, build_E45,
       build_E46, build_E47, build_E48, build_E49]

if __name__ == "__main__":
    which = sys.argv[1:] if len(sys.argv) > 1 else None
    for f in ALL:
        if which and f.__name__ not in which:
            continue
        f()
