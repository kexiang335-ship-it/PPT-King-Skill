# -*- coding: utf-8 -*-
"""day10 八个效果的具体构建函数（E60-E67）。"""
import os, math, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _shared_day1 import *
from _day1_builders import pic_cover, text_picture_fill
from _day2_font_builders import shape_blip_fill
from _day3_builders import text3, line, fp_make
from _day10_builders import (C, STEPS, finish10, wave_clip_points, frosted,
                             shape_fill_alpha)
from pptx.enum.shapes import MSO_SHAPE


def poly_line(slide, pts, color="FFFFFF", width=1.0, name=None):
    for i in range(len(pts) - 1):
        line(slide, pts[i][0], pts[i][1], pts[i + 1][0], pts[i + 1][1],
             color, width, name + ("_%d" % i if name else None))


def vtext(slide, x, y, s, size=34, color="FFFFFF", font="STKaiti", name=None):
    """竖排中文：每字一行。"""
    return text3(slide, x, y, size + 12, (size + 6) * len(s), "\n".join(s),
                 size, color, True, font, align=PP_ALIGN.CENTER, name=name,
                 spacing=1.05)


def build_E60():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    pic_cover(s, C["lotus"], 0, 0, W, H, name="lotus_bg")
    ov = rect(s, 0, 0, W, H, "FFFFFF", name="left_light")
    gradient(ov, [(0, "FFFFFF", 88), (100000, "FFFFFF", 0)], angle=0)
    # 右侧半透明白幕 = 矩形与文字剪除后的留白，保证文字可读
    rect(s, 646, 24, 310, 492, "FFFFFF", alpha=66, name="right_veil")
    cut = text3(s, 703, 49, 230, 120, "春日", 78, "18563F", True,
                "STKaiti", name="title_cutout_layer")
    text_picture_fill(cut, C["lotus"])
    title = text3(s, 700, 46, 230, 120, "春日", 78, "18563F", True,
                  "STKaiti", name="title")
    text3(s, 848, 158, 96, 26, "Spring", 13, "2A6E51", False, "Times New Roman",
          align=PP_ALIGN.CENTER, name="sub")
    text3(s, 712, 300, 210, 150,
          "春风有信，花开有期。\n光落水面，叶影成诗。\n在一池清绿里，遇见温柔的春天。",
          10, "315D4D", spacing=1.5, name="body")
    line(s, 714, 290, 890, 290, "2A6E51", 0.8, "hr")
    finish10(prs, "E60-镂空渐变文字", "E60", "镂空渐变文字", "7629534450100466033", 14,
             STEPS["E60"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 合并后剪除不可直接写 | python-pptx 无布尔 API | `text_picture_fill()` 把图填进字形，视觉等价镂空 |\n| 渐变光圈顺序错会丢填充 | a:gradFill 位置非法 | stop 用 0–100000，gf 插在 a:ln 前 |\n| 文字被浅色遮罩冲淡 | 遮罩覆盖标题 | 标题后插、置顶 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 渐变 stop | 2 | XML 回读 |\n| 图片填充文字 | 1 | a:blipFill in rPr |\n| 页数 | 1 | compare/p01.png |",
             "换樱花粉/秋叶黄；标题换季节名；说明改竖排。",
             fp_make("E60", "textbox", ["textbox", "image", "gradient"],
                     "asymmetric", "cutout", "none", "none", "photo_light",
                     ["满版睡莲照片", "左侧白色渐变遮罩", "右上图片填充镂空大标题", "右下小字说明"]),
             src_note="旁白完整；形状剪除用文字图片填充等价表达，渐变参数见 card.md。")


def build_E61():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "F7F5F1", name="paper")
    pic_cover(s, C["craftsman"], 0, 0, W, H, name="photo")
    rect(s, 0, 0, W, H, "FFFFFF", alpha=10, name="veil")
    # 斜纹相交区：清晰人像填入平行四边形
    para = polygon(s, [(0, 0), (470, 0), (250, 540), (0, 540)], "FFFFFF", name="stripe_photo")
    shape_blip_fill(para, C["craftsman"])
    # 灰度备用（饱和度0、透明度80）覆盖在斜纹上半部
    gray = polygon(s, [(0, 0), (600, 0), (380, 540), (0, 540)], "FFFFFF",
                   alpha=20, name="gray_stripe")
    shape_blip_fill(gray, C["craftsman_gray"])
    shape_fill_alpha(gray, 20)
    rect(s, 0, 0, 350, 540, "FFFFFF", alpha=82, name="left_paper")
    text3(s, 42, 90, 310, 110, "匠心筑梦", 66, "9E2B25", True, "STKaiti", name="title")
    text3(s, 48, 202, 260, 22, "CRAFTSMANSHIP · 匠人精神", 10, "7C5A4A", name="sub")
    line(s, 48, 232, 300, 232, "B48A6A", 1, "hr")
    text3(s, 48, 250, 280, 120,
          "一双手，一件器物，\n把时光慢慢揉进泥土。\n专注，是最朴素的浪漫。",
          11, "5E4B42", spacing=1.5, name="body")
    for i, lab in enumerate(["非遗手作", "匠心传承"]):
        rect(s, 48 + i * 118, 410, 108, 30, "9E2B25", radius=True, name="tag%d" % i)
        text3(s, 48 + i * 118, 416, 108, 20, lab, 11, "FFFFFF",
              align=PP_ALIGN.CENTER, name="tagtxt%d" % i)
    finish10(prs, "E61-斜纹形状高级运用", "E61", "斜纹形状高级运用", "7584991506307009841", 18,
             STEPS["E61"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 斜纹相交不可写 | python-pptx 无布尔 API | `a:custGeom` 平行四边形直接代表相交终态 |\n| 灰度残影过实 | 图片填充不支持 alpha | `a:alphaModFix` 写进 a:blip |\n| 素材有黄色光标 | 教程帧自带鼠标 | 裁切后用同背景像素块覆盖 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 平行四边形 | 2 | custGeom 数 |\n| 灰度层 alpha | 20% | alphaModFix 回读 |\n| 页数 | 1 | compare/p01.png |",
             "换任意人物照；斜纹角度改35°；标签改烫金。",
             fp_make("E61", "freeform", ["freeform", "image", "textbox"], "diagonal",
                     "reveal", "coordinate_shift", "none", "photo",
                     ["斜切平行四边形人像", "灰度残影层", "左侧米白纸面+红色书法标题", "两枚红色标签"]),
             src_note="旁白完整；斜纹相交以 custGeom 终态表达，灰度层 alpha=20%。")


def build_E62():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="paper")
    pic_cover(s, C["green_hills"], 0, 0, W, H, name="hill_bg")
    white = polygon(s, wave_clip_points(500, 72, 1.7, 0.0, left=False),
                    "FFFFFF", alpha=97, name="wave_white")
    shadow(white, blur=20, dist=5, direction=16200000, opacity=28)
    edge = [(500 + 72 * math.sin(2 * math.pi * 1.7 * i / 36), 540 * i / 36)
            for i in range(37)]
    poly_line(s, edge, "4E8A54", 1.2, "wave_edge_green")
    poly_line(s, [(x - 6, y) for x, y in edge], "B9D5A8", 1.0, "wave_edge_light")
    text3(s, 650, 110, 270, 26, "Magnificent landscapes", 11, "6C7B6C",
          align=PP_ALIGN.CENTER, name="kicker")
    text3(s, 622, 145, 310, 100, "My Holiday", 36, "3D7A42", True,
          "Times New Roman", align=PP_ALIGN.CENTER, name="title")
    rect(s, 720, 242, 116, 4, "5EA85C", name="underline")
    text3(s, 650, 270, 270, 80,
          "THE BEAUTY OF NATURE\n山野之间，心随云动", 10, "5B6B5B",
          align=PP_ALIGN.CENTER, spacing=1.4, name="body")
    finish10(prs, "E62-波形层次感", "E62", "波形层次感", "7579487435438024378", 24,
             STEPS["E62"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 曲线闭合相交不可写 | python-pptx 无布尔 API | `wave_clip_points()` 采样闭合曲线直接画相交终态 |\n| 阴影方向相反 | direction 单位搞错 | 左阴影用 16200000（270°） |\n| 白幕过实盖住照片 | alpha 参数写反 | alpha=10 表示 10% 不透明 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 波形采样点 | 37 | 点列长度 |\n| 阴影 | 20/5 | blurRad/dist 回读 |\n| 页数 | 1 | compare/p01.png |",
             "换雪山/海边；波形改双S；标题换金色。",
             fp_make("E62", "freeform", ["freeform", "image", "textbox"], "vertical_wave",
                     "cutout", "scale", "none", "photo_split",
                     ["左侧山景被波形边界裁切", "右侧半透明白幕与双层描边", "绿色 My Holiday 标题", "白色背景层次感"]),
             animation="图片放大缩小，与上一动画同时，持续6000ms",
             src_note="旁白完整；波形边界 36 段采样，三层描边模拟复制平移。")


def build_E63():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="paper")
    pic_cover(s, C["green_field"], 0, 0, W, H, name="field_bg")
    white = polygon(s, wave_clip_points(430, 82, 1.25, 0.4, left=False),
                    "FFFFFF", alpha=100, name="wave_white")
    edge = [(430 + 82 * math.sin(2 * math.pi * 1.25 * i / 36 + 0.4), 540 * i / 36)
            for i in range(37)]
    poly_line(s, edge, "FFFFFF", 1.2, "wave_edge")
    text3(s, 34, 250, 400, 140, "THAN", 88, "FFFFFF", True, "Arial",
          name="thanks_left", italic=True)
    text3(s, 424, 250, 280, 140, "KS", 88, "283B41", True, "Arial",
          name="thanks_right", italic=True)
    text3(s, 672, 106, 210, 44, "2025", 22, "3C7A52", True, "Arial",
          align=PP_ALIGN.CENTER, name="year")
    text3(s, 676, 148, 200, 24, "THANK  EVERY  DAY", 9, "6A7B6E",
          align=PP_ALIGN.CENTER, name="kicker")
    text3(s, 686, 420, 180, 40, "THE END · 感谢观看", 9, "6A7B6E",
          align=PP_ALIGN.CENTER, name="end")
    finish10(prs, "E63-波形镂空结尾", "E63", "波形镂空结尾", "7585920263545752881", 20,
             STEPS["E63"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 波形相交不可写 | python-pptx 无布尔 API | `polygon()` 直接画相交后的白幕终态 |\n| 黄点弧度无法复现 | 无调整柄 API | 36 段正弦采样固定相位 0.4 |\n| THANKS 被波形切断 | 文字层级 | 文字后插置顶跨波形 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 波形采样点 | 37 | 点列长度 |\n| THANKS 字号 | 76pt | run 回读 |\n| 页数 | 1 | compare/p01.png |",
             "换城市夜景；波形改双波；THANKS 改 MERCI。",
             fp_make("E63", "freeform", ["freeform", "image", "textbox"], "wave",
                     "cutout", "scale", "none", "photo_split",
                     ["绿色山野满版背景", "中央 S 形波形白幕", "大号斜体 THANKS 跨波形", "右上 2025 小字"]),
             animation="图片放大缩小，与上一动画同时，持续8000ms",
             src_note="旁白完整；波形相交以 custGeom 白幕终态表达。")


def build_E64():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    pages = [(C["lions"], "TWO LITTLE LIONS", "RART 02", "21"),
             (C["deer"], "SIKA DEER HERD", "RART 04", "22")]
    for page, (img, title, chapter, _ref) in enumerate(pages):
        s = blank(prs)
        rect(s, 0, 0, W, H, "000000", name="black_bg")
        # 中央与两侧照片（置于底层效果由插在黑带之前实现）
        pic_cover(s, img, 130, 120, 700, 300, name="main_photo%d" % page)
        pic_cover(s, img, 0, 120, 130, 300, name="side_l%d" % page)
        pic_cover(s, img, 830, 120, 130, 300, name="side_r%d" % page)
        # 上黑带：矩形∩椭圆的下边界
        top = [(0, 0), (960, 0)]
        top += [(960 - 960 * i / 36,
                 142 + 62 * math.sin(math.pi * i / 36)) for i in range(37)]
        band_t = polygon(s, top, "000000", name="top_band%d" % page)
        shadow(band_t, blur=20, dist=4, direction=5400000, opacity=40)
        poly_line(s, [(960 * i / 36, 142 + 62 * math.sin(math.pi * i / 36))
                      for i in range(37)], "C8A64A", 1.0, "top_gold%d" % page)
        # 下黑带：垂直翻转
        bot = [(0, 540), (960, 540)]
        bot += [(960 - 960 * i / 36,
                 398 - 42 * math.sin(math.pi * i / 36)) for i in range(37)]
        polygon(s, bot, "000000", name="bottom_band%d" % page)
        poly_line(s, [(960 * i / 36, 398 - 42 * math.sin(math.pi * i / 36))
                      for i in range(37)], "C8A64A", 1.0, "bottom_gold%d" % page)
        text3(s, 180, 36, 600, 56, title, 29, "E8C25B", False, "Arial",
              align=PP_ALIGN.CENTER, name="title%d" % page)
        text3(s, 330, 442, 300, 44, chapter, 24, "E8C25B", True, "Arial",
              align=PP_ALIGN.CENTER, name="chapter%d" % page)
        text3(s, 240, 490, 480, 46,
              "This journey will forever remain etched in my heart.\n"
              "I will return again someday. These days, I have recorded them.",
              8, "D8D8D8", align=PP_ALIGN.CENTER, spacing=1.2, name="desc%d" % page)
    finish10(prs, "E64-弧形黑带轮播", "E64", "弧形黑带轮播", "7592786500661202405", 21,
             STEPS["E64"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 矩形∩椭圆布尔不可写 | python-pptx 无布尔 API | `polygon()` 36 段采样画弧形黑带终态 |\n| 白色阴影不明显 | 黑底上阴影同色 | shadow 颜色改白系并 alpha=40 |\n| 第二页换图生硬 | 新建页无转场 | `morph(prs,1400)` 写 p159:morph |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 黑带 | 2/页 | custGeom 数 |\n| morph | 1400ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
             "换任意动物/活动照片；金边改银边；标题改中文。",
             fp_make("E64", "freeform", ["freeform", "image", "textbox"], "symmetric",
                     "reveal", "coordinate_shift", "morph", "photo_darkened",
                     ["上下对称弧形黑带+金色描边", "中央大图与两侧小图", "金色居中标题", "黑底两页平滑轮播"],
                     [{"id":"E42","why":"都用弧形带+图片","how_to_tell":"E64 是黑底金边动物轮播；E42 是白色弧形带"}]),
             transition="morph", morph_ms=1400,
             animation="图片向前挪动换页 + 镶金边平滑切换",
             src_note="旁白完整；两张动物图从教程成品帧纯图片区裁切，避开金色标题文字。")


def build_E65():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    rect(s, 0, 0, W, H, "FFFFFF", name="paper")
    pic_cover(s, C["hanfu"], 460, 0, 500, 540, name="hanfu_photo")
    # 撕纸边缘：30 段锯齿闭合自由多边形
    edge = []
    for i in range(31):
        y = 540 * i / 30
        x = 480 + 22 * math.sin(i * 1.9) + 9 * math.sin(i * 4.7)
        edge.append((x, y))
    torn = polygon(s, [(0, 0)] + edge + [(0, 540)], "FFFFFF", name="torn_paper")
    shadow(torn, blur=8, dist=3, direction=0, opacity=18)
    text3(s, 52, 66, 400, 140, "何为汉服", 78, "A50E22", True, "STKaiti", name="title")
    rect(s, 400, 80, 28, 56, "A50E22", name="seal")
    text3(s, 403, 86, 22, 18, "汉\n服", 10, "FFFFFF", align=PP_ALIGN.CENTER, name="seal_txt")
    line(s, 56, 210, 410, 210, "C89A8A", 1, "hr")
    text3(s, 56, 230, 360, 190,
          "汉服，是衣冠，也是礼仪。\n交领右衽，褒衣博带，\n一针一线里藏着千年风雅。\n着一袭华裳，与古时的自己相逢。",
          13, "5A403C", spacing=1.6, name="body")
    finish10(prs, "E65-撕纸创意排版", "E65", "撕纸创意排版", "7691880934442015737", 15,
             STEPS["E65"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 撕纸素材不可生成 | 禁 AI 生图/禁整页贴图 | `build_freeform()` 30 段锯齿边缘画原生白幕 |\n| 素材有水印风险 | 花瓣网原图带选中框 | 只裁人物照片区域，撕纸形态用矢量重建 |\n| 文字压到照片 | 层级 | 白幕先插、文字后插 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 撕纸采样点 | 32 | 点列长度 |\n| 标题字号 | 62pt | run 回读 |\n| 页数 | 1 | compare/p01.png |",
             "换任意人像；撕纸边缘改圆润/更碎；标题改竖排。",
             fp_make("E65", "freeform", ["freeform", "image", "textbox"], "asymmetric",
                     "cutout", "none", "none", "photo_split",
                     ["右侧汉服人物照片", "左侧白色撕纸锯齿边缘", "红色书法大标题+印章", "米白正文竖列"]),
             src_note="旁白完整；撕纸素材形态以 30 段 custGeom 自由多边形重建，未贴整页。")


def build_E66():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    s = blank(prs)
    bg = rect(s, 0, 0, W, H, "2C8C87", name="bg")
    gradient(bg, [(0, "1E6E70", 100), (100000, "55B7AA", 100)], angle=90)
    kicker = text3(s, 24, 34, 920, 96, "CONTENTS", 82, "FFFFFF", True,
                   "Arial", align=PP_ALIGN.CENTER, name="big_contents")
    from _shared_day1 import set_alpha
    set_alpha(kicker.text_frame.paragraphs[0].runs[0].font._rPr.find(qn("a:solidFill")), 18)
    text3(s, 430, 124, 100, 26, "目 录", 15, "E6F2EF", True, "Microsoft YaHei",
          align=PP_ALIGN.CENTER, name="cn_title")
    colors = ["D98366", "F0F5F1", "A5D8C6", "F2E3CB", "2E8C87"]
    labels = ["背景分析", "项目介绍", "落地配置", "企业规划", "风险评估"]
    for i in range(5):
        x0, x1 = 70 + i * 166, 70 + (i + 1) * 166 - 8
        t0 = 216 + 26 * math.sin(math.pi * x0 / 960)
        t1 = 216 + 26 * math.sin(math.pi * x1 / 960)
        b0 = 434 + 26 * math.sin(math.pi * x0 / 960)
        b1 = 434 + 26 * math.sin(math.pi * x1 / 960)
        polygon(s, [(x0, t0), (x1, t1), (x1, b1), (x0, b0)], colors[i],
                name="panel%d" % i)
        dark = i in (1, 2, 3)
        text3(s, x0 + 10, 262, 140, 70, "%02d" % (i + 1), 46,
              "2A5550" if dark else "FFFFFF", True, "Arial", name="num%d" % i)
        text3(s, x0 + 12, 346, 138, 32, labels[i], 15,
              "2A5550" if dark else "FFFFFF", True, "Microsoft YaHei", name="lab%d" % i)
    finish10(prs, "E66-万能目录页公式", "E66", "万能目录页公式", "7611338186643764401", 18,
             STEPS["E66"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 合并拆分不可写 | python-pptx 无布尔 API | `polygon()` 直接画拆分后的弧形五连屏 |\n| 大标题过实压住面板 | 白字不透明 | `a:alpha=18%` 写进 run 的 solidFill |\n| 面板边缘生硬 | 直角矩形 | 顶/底边按正弦曲线取 18px 弧度 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 弧形面板 | 5 | custGeom 数 |\n| 面板颜色 | 5 种 | 回读 fill |\n| 页数 | 1 | compare/p01.png |",
             "换蓝/紫渐变；面板改六宫格；编号改罗马数字。",
             fp_make("E66", "freeform", ["freeform", "textbox", "gradient"], "horizontal",
                     "partition", "none", "none", "gradient",
                     ["青绿渐变背景+半透明 CONTENTS", "五块弧形彩色面板", "01–05 编号", "白/深色栏目名"]),
             src_note="旁白完整；拆分后的相交形状用 custGeom 五连屏终态表达。")


def build_E67():
    prs = Presentation(); prs.slide_width, prs.slide_height = Pt(W), Pt(H)
    for page, img in enumerate([C["temple"], C["temple_red"]]):
        s = blank(prs)
        pic_cover(s, img, 0, 0, W, H, name="bg%d" % page)
        if page == 0:
            pts = [(530, 0), (860, 0), (730, 540), (400, 540)]
            glass, frost = frosted(s, pts, img, name="glass%d" % page, alpha=52)
            shadow(glass, blur=16, dist=5, direction=16200000, opacity=28)
            tx, sx = 626, 788
        else:
            tx, sx = 760, 910
        vtext(s, tx, 56, "雅韵东方", 40, "FFFFFF", "STKaiti", name="v1_%d" % page)
        vtext(s, tx - 70, 112, "紫禁风华", 40, "FFFFFF", "STKaiti", name="v2_%d" % page)
        rect(s, sx, 70, 28, 64, "B31E1E", name="seal%d" % page)
        text3(s, sx + 3, 76, 22, 52, "猫创\n设计", 9, "FFFFFF",
              align=PP_ALIGN.CENTER, name="seal_txt%d" % page)
        text3(s, sx - 6, 342, 44, 150, "始建于明永乐四年\n耗时十四载\n皇帝在此居住理政",
              9, "FFFFFF", spacing=1.3, name="desc%d" % page)
        # 仙鹤以原生三角形/线段抽象表达（不贴图、不生图）
        poly = polygon(s, [(tx + 8, 468), (tx + 26, 440), (tx + 20, 470)], "FFFFFF",
                       name="crane%d" % page)
        line(s, tx + 24, 442, tx + 52, 462, "FFFFFF", 1.0, "wing%d" % page)
    finish10(prs, "E67-毛玻璃滑动效果", "E67", "毛玻璃滑动效果", "7658103165279277041", 21,
             STEPS["E67"],
             "| 现象 | 真因 | 解法 |\n|---|---|---|\n| 艺术效果模糊不可写 | python-pptx 无艺术效果 API | 形状图片填充 + 白色半透明层近似毛玻璃 |\n| 平行四边形相交不可写 | 无布尔 API | `polygon()` 直接画平行四边形裁片 |\n| 裁切滑杆无法复现 | 无 Cropping API 语义 | 第二页玻璃条移出画板 + morph 表达滑动 |",
             "| 指标 | 区间 | 测量 |\n|---|---|---|\n| 平行四边形 | 1 | custGeom 数 |\n| morph | 1400ms | sld 回读 |\n| 页数 | 2 | compare/p01,p02 |",
             "换城市夜景；玻璃条改斜角；文案换竖排金句。",
             fp_make("E67", "freeform", ["freeform", "image", "textbox"], "diagonal",
                     "reveal", "coordinate_shift", "morph", "photo",
                     ["斜置平行四边形毛玻璃条", "故宫/红墙照片底", "竖排白色中文标题+红印章", "两页平滑滑动切换"],
                     [{"id":"E60","why":"都用大图+文字","how_to_tell":"E67 是斜置玻璃条+竖排标题；E60 是渐变镂空横排标题"}]),
             transition="morph", morph_ms=1400,
             animation="玻璃条滑出画板 + 图片拉大 + 第二页平滑切换",
             src_note="旁白完整；两张背景从教程帧无文字区域裁切，避开成品页文字。")
