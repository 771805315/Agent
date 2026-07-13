# -*- coding: utf-8 -*-
"""
Agent架构从洞察到工程化落地 —— 汇报PPT生成器

设计目标:
  * 全部使用 PowerPoint 原生形状 / 文本框绘制, 生成的 .pptx 完全可编辑;
  * 现代科技风视觉体系, 内容丰富, 凸显亮点与价值, 关键流程用示例说明;
  * 第三章 (第5~7页) 仅生成"模板骨架", 便于使用者自行补充内容.

运行: python3 deck.py
输出: Agent架构从洞察到工程化落地.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ----------------------------------------------------------------------------
# 主题 / 调色板
# ----------------------------------------------------------------------------
NAVY   = RGBColor(0x0E, 0x1E, 0x3C)   # 深底
NAVY2  = RGBColor(0x16, 0x2A, 0x4E)   # 次深底
BLUE   = RGBColor(0x2D, 0x6C, 0xDF)   # 主蓝
BLUE_L = RGBColor(0x5B, 0x8D, 0xEF)   # 浅蓝
TEAL   = RGBColor(0x12, 0xB5, 0xA5)   # 青
ORANGE = RGBColor(0xFF, 0x9F, 0x1C)   # 橙
RED    = RGBColor(0xEF, 0x5B, 0x5B)   # 红(痛点)
GREEN  = RGBColor(0x2F, 0xBF, 0x71)   # 绿(收益)
PURPLE = RGBColor(0x7A, 0x5C, 0xF0)   # 紫

BG     = RGBColor(0xF5, 0xF7, 0xFB)   # 页面浅底
CARD   = RGBColor(0xFF, 0xFF, 0xFF)   # 卡片白
CARD_D = RGBColor(0x1D, 0x33, 0x5C)   # 深色卡片
INK    = RGBColor(0x1A, 0x22, 0x33)   # 主文字
GRAY   = RGBColor(0x63, 0x6E, 0x82)   # 次文字
GRAY_L = RGBColor(0x9A, 0xA5, 0xB8)   # 弱文字
LINE   = RGBColor(0xDD, 0xE3, 0xEF)   # 分隔线
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
INK_ON = RGBColor(0xEA, 0xF0, 0xFB)   # 深底上的浅字

FONT = "微软雅黑"

EMU = 914400
SW, SH = 13.333, 7.5   # 16:9


# ----------------------------------------------------------------------------
# 底层辅助
# ----------------------------------------------------------------------------
def _set_font(run, size, color, bold=False, italic=False, name=FONT):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def _no_line(shape):
    shape.line.fill.background()


def _solid(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color


def rect(slide, x, y, w, h, fill=None, line=None, line_w=1.0,
         rounded=False, radius=0.08, shadow=False):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        _solid(shp, fill)
    if line is None:
        _no_line(shp)
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    if shadow:
        _apply_shadow(shp)
    return shp


def shape(slide, mso, x, y, w, h, fill=None, line=None, line_w=1.0):
    shp = slide.shapes.add_shape(mso, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        _solid(shp, fill)
    if line is None:
        _no_line(shp)
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    return shp


def _apply_shadow(shp):
    """轻微投影, 提升卡片层次感."""
    spPr = shp._element.spPr
    # 移除已有效果
    for tag in ("a:effectLst",):
        e = spPr.find(qn(tag))
        if e is not None:
            spPr.remove(e)
    eff = spPr.makeelement(qn("a:effectLst"), {})
    sh = eff.makeelement(qn("a:outerShdw"), {
        "blurRad": "90000", "dist": "38100", "dir": "5400000", "rotWithShape": "0"})
    clr = sh.makeelement(qn("a:srgbClr"), {"val": "1A2233"})
    alpha = clr.makeelement(qn("a:alpha"), {"val": "18000"})
    clr.append(alpha)
    sh.append(clr)
    eff.append(sh)
    spPr.append(eff)


def _dash(shp, color=GRAY_L, w=1.25):
    shp.line.color.rgb = color
    shp.line.width = Pt(w)
    ln = shp.line._get_or_add_ln()
    d = ln.find(qn("a:prstDash"))
    if d is None:
        d = ln.makeelement(qn("a:prstDash"), {})
        ln.append(d)
    d.set("val", "dash")


def text(slide, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         line_spacing=1.0, wrap=True):
    """runs: list of paragraphs; each para is list of (txt, size, color, bold, italic)-dicts
       or a simple dict for single run."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = para.get("align", align)
        if line_spacing:
            p.line_spacing = para.get("ls", line_spacing)
        p.space_before = Pt(para.get("sb", 0))
        p.space_after = Pt(para.get("sa", 2))
        for seg in para["segs"]:
            r = p.add_run()
            r.text = seg[0]
            _set_font(r, seg[1], seg[2], seg[3] if len(seg) > 3 else False,
                      seg[4] if len(seg) > 4 else False)
    return tb


def P(segs, align=None, ls=None, sb=0, sa=2):
    d = {"segs": segs, "sb": sb, "sa": sa}
    if align is not None:
        d["align"] = align
    if ls is not None:
        d["ls"] = ls
    return d


def slide_blank(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    return s


# ----------------------------------------------------------------------------
# 版式组件
# ----------------------------------------------------------------------------
def page_bg(slide, color=BG):
    rect(slide, 0, 0, SW, SH, fill=color)


def header(slide, kicker, title, accent=BLUE):
    """内容页页眉: 左侧色条 + 章节 kicker + 大标题."""
    rect(slide, 0.7, 0.62, 0.12, 0.86, fill=accent, rounded=True, radius=0.5)
    text(slide, 0.95, 0.58, 11.5, 0.34,
         [P([(kicker, 12.5, GRAY, True)])])
    text(slide, 0.95, 0.86, 11.5, 0.64,
         [P([(title, 27, INK, True)])])
    rect(slide, 0.7, 1.62, SW - 1.4, 0.018, fill=LINE)


def footer(slide, page_no=None):
    text(slide, 0.7, 7.02, 6.0, 0.3,
         [P([("Agent架构从洞察到工程化落地", 9, GRAY_L, False)])],
         anchor=MSO_ANCHOR.MIDDLE)
    text(slide, 0.7, 7.02, 5.0, 0.3,
         [P([("用确定性流程约束不确定性生成", 9, BLUE, True)])],
         anchor=MSO_ANCHOR.MIDDLE)
    # 上面两个重叠, 修正: 放置在不同位置
    if page_no is not None:
        text(slide, SW - 1.9, 7.02, 1.2, 0.3,
             [P([(page_no, 9, GRAY_L, True)], align=PP_ALIGN.RIGHT)],
             anchor=MSO_ANCHOR.MIDDLE)


def footer_clean(slide, page_no=None):
    rect(slide, 0.7, 6.98, SW - 1.4, 0.014, fill=LINE)
    text(slide, 0.7, 7.04, 7.0, 0.3,
         [P([("用确定性流程约束不确定性生成", 9.5, BLUE, True)])],
         anchor=MSO_ANCHOR.MIDDLE)
    if page_no is not None:
        text(slide, SW - 2.4, 7.04, 1.7, 0.3,
             [P([(page_no, 9.5, GRAY_L, True)], align=PP_ALIGN.RIGHT)],
             anchor=MSO_ANCHOR.MIDDLE)


def chip(slide, x, y, w, h, txt, fill, txt_color=WHITE, size=11, bold=True):
    c = rect(slide, x, y, w, h, fill=fill, rounded=True, radius=0.5)
    text(slide, x, y, w, h, [P([(txt, size, txt_color, bold)], align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)
    return c


def card(slide, x, y, w, h, fill=CARD, line=LINE, shadow=True, radius=0.05):
    c = rect(slide, x, y, w, h, fill=fill, line=line, line_w=1.0,
             rounded=True, radius=radius, shadow=shadow)
    return c


def bullets(slide, x, y, w, h, items, size=12.5, color=INK, gap=6,
            marker="▪", marker_color=BLUE, ls=1.12):
    paras = []
    for it in items:
        segs = [(marker + "  ", size, marker_color, True)]
        if isinstance(it, tuple):
            # (lead_bold, rest)
            segs.append((it[0], size, color, True))
            if len(it) > 1 and it[1]:
                segs.append((it[1], size, color, False))
        else:
            segs.append((it, size, color, False))
        paras.append(P(segs, sa=gap, ls=ls))
    text(slide, x, y, w, h, paras)


# ----------------------------------------------------------------------------
# 特殊页
# ----------------------------------------------------------------------------
def decor_corner(slide):
    """深色页装饰: 半透明圆/线."""
    for (cx, cy, d, col) in [(11.6, 0.5, 3.4, NAVY2), (12.6, 6.0, 2.6, NAVY2)]:
        o = shape(slide, MSO_SHAPE.OVAL, cx, cy, d, d, fill=col)
        o.line.fill.background()


def build_title(prs):
    s = slide_blank(prs)
    rect(s, 0, 0, SW, SH, fill=NAVY)
    decor_corner(s)
    # 顶部装饰线 + 品类标签
    rect(s, 1.0, 1.55, 0.7, 0.09, fill=ORANGE, rounded=True, radius=0.5)
    chip(s, 1.0, 1.85, 3.5, 0.42, "家庭智能体 · 端侧工程化实践", NAVY2,
         txt_color=INK_ON, size=12)
    # 主标题
    text(s, 1.0, 2.55, 11.4, 2.0,
         [P([("Agent架构", 52, WHITE, True)]),
          P([("从洞察到工程化落地", 52, WHITE, True)], sb=4)], line_spacing=1.05)
    # 核心亮点 pill
    rect(s, 1.0, 4.85, 8.3, 0.72, fill=BLUE, rounded=True, radius=0.5)
    text(s, 1.0, 4.85, 8.3, 0.72,
         [P([("核心理念   ", 13, INK_ON, True),
             ("用确定性流程约束不确定性生成", 17, WHITE, True)], align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)
    # 副标题
    text(s, 1.0, 5.9, 11.0, 0.5,
         [P([("洞察先行  ·  架构定义  ·  规范驱动    —— Harness 提供物理执行基座，GC-SOP 提供行为规范约束",
              12.5, GRAY_L, False)])])
    # 底部信息
    rect(s, 1.0, 6.72, 0.05, 0.32, fill=ORANGE)
    text(s, 1.15, 6.68, 11.0, 0.4,
         [P([("汇报人：___________        日期：___________", 11, GRAY_L, False)])],
         anchor=MSO_ANCHOR.MIDDLE)
    return s


def build_agenda(prs):
    s = slide_blank(prs)
    page_bg(s)
    text(s, 0.7, 0.62, 8, 0.5, [P([("目录  CONTENTS", 13, GRAY, True)])])
    text(s, 0.7, 0.95, 10, 0.7, [P([("汇报结构", 30, INK, True)])])
    rect(s, 0.7, 1.7, 3.4, 0.09, fill=BLUE, rounded=True, radius=0.5)

    items = [
        ("01", "背景、痛点与目标", "时代机遇 · 产业鸿沟 · 破局目标", BLUE),
        ("02", "解题思路与架构定义", "洞察先行 · 架构定义 · 规范驱动", TEAL),
        ("03", "GC-SOP 的实践、创新与拓展", "体系全貌 · 核心创新 · 场景拓展（重点）", ORANGE),
        ("04", "总结与范式意义", "范式转移 · 效能全景 KPI 看板", PURPLE),
    ]
    y = 2.15
    for num, t, sub, col in items:
        card(s, 0.7, y, 11.93, 1.02, radius=0.08)
        rect(s, 0.7, y, 0.14, 1.02, fill=col)
        text(s, 1.05, y, 1.5, 1.02, [P([(num, 34, col, True)])],
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, 2.35, y + 0.16, 9.9, 0.5, [P([(t, 18, INK, True)])])
        text(s, 2.35, y + 0.6, 9.9, 0.35, [P([(sub, 12, GRAY, False)])])
        y += 1.18
    footer_clean(s)
    return s


def build_divider(prs, num, title, subtitle, accent=BLUE):
    s = slide_blank(prs)
    rect(s, 0, 0, SW, SH, fill=NAVY)
    decor_corner(s)
    rect(s, 1.0, 2.35, 0.9, 0.11, fill=accent, rounded=True, radius=0.5)
    text(s, 0.95, 2.7, 6, 2.0, [P([(num, 120, accent, True)])])
    text(s, 3.15, 3.02, 9.2, 1.2, [P([(title, 38, WHITE, True)])])
    text(s, 3.2, 4.05, 9.0, 0.6, [P([(subtitle, 15, GRAY_L, False)])])
    rect(s, 3.2, 3.9, 4.2, 0.03, fill=NAVY2)
    return s


# ----------------------------------------------------------------------------
# 第一章
# ----------------------------------------------------------------------------
def build_p1(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第一章 · 背景、痛点与目标", "时代机遇与产业鸿沟", BLUE)

    # 冲突横幅
    y0 = 1.78
    card(s, 0.7, y0, 5.75, 0.86, radius=0.1)
    rect(s, 0.7, y0, 0.14, 0.86, fill=GREEN)
    text(s, 1.0, y0 + 0.1, 5.3, 0.4, [P([("外面很精彩", 15, INK, True),
         ("   通用框架繁荣", 11.5, GRAY, False)])])
    text(s, 1.0, y0 + 0.47, 5.3, 0.35,
         [P([("2026 智能体爆发元年，通用能力空前繁荣", 11, GRAY, False)])])

    shape(s, MSO_SHAPE.OVAL, 6.32, y0 + 0.14, 0.58, 0.58, fill=NAVY)
    text(s, 6.32, y0 + 0.14, 0.58, 0.58, [P([("VS", 13, WHITE, True)], align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)

    card(s, 7.05, y0, 5.58, 0.86, radius=0.1)
    rect(s, 7.05, y0, 0.14, 0.86, fill=RED)
    text(s, 7.35, y0 + 0.1, 5.1, 0.4, [P([("家里很无奈", 15, INK, True),
         ("   端侧落地艰难", 11.5, GRAY, False)])])
    text(s, 7.35, y0 + 0.47, 5.1, 0.35,
         [P([("弱算力 / 低延迟 / 高隐私，通用能力难落地", 11, GRAY, False)])])

    # 宏观背景 + 产业定位（整条）
    y1 = 2.8
    card(s, 0.7, y1, 11.93, 0.92, radius=0.06)
    text(s, 1.0, y1 + 0.12, 3.4, 0.55,
         [P([("25.2", 34, BLUE, True), (" 万★", 14, BLUE, True)])])
    text(s, 1.02, y1 + 0.6, 3.4, 0.3,
         [P([("OpenClaw 开源星标 · 通用框架繁荣缩影", 10, GRAY, False)])])
    rect(s, 4.55, y1 + 0.18, 0.014, 0.56, fill=LINE)
    text(s, 4.85, y1 + 0.13, 7.6, 0.34,
         [P([("产业定位  ", 12, INK, True),
             ("聚焦家庭场景端侧设备（家庭智能体）", 12, GRAY, False)])])
    text(s, 4.85, y1 + 0.5, 7.6, 0.34,
         [P([("硬约束  ", 12, INK, True),
             ("弱算力 · 低延迟 · 高隐私 · 断网可用", 12, GRAY, False)])])

    # 三大落地鸿沟（结合真实例子）
    text(s, 0.7, 3.88, 8, 0.32, [P([("三大落地鸿沟", 14, INK, True),
         ("   —— 结合真实场景说明「为什么落不了地」", 10.5, GRAY, False)])])
    gaps = [
        ("资源鸿沟", RED,
         "通用架构依赖云端大算力与运行时，无法落地端侧嵌入式设备。",
         "让通用 Agent 跑家庭温控，默认拉起 Python 运行时 + 云端大模型调用，需 ~2GB 内存且必须联网；"
         "而目标设备仅 Cortex-M 级、RAM 512KB、要求断网可用 —— 直接跑不起来。"),
        ("闭环鸿沟", ORANGE,
         "迭代慢，难以实现「感知→规划→执行」的主动服务闭环。",
         "现有产业 Agent「问一句答一句」，无法在「客厅无人 + 温度>28℃」时主动关空调；"
         "新增一条主动策略要走两周迭代，做不到实时主动服务。"),
        ("内容鸿沟", PURPLE,
         "AI 架构文档满是代码细节与「黑话」，缺乏顶层抽象。",
         "让 AI 写架构文档，产出 200+ 行函数指针与宏定义，评审时看不出「感知/规划/执行」如何划分，"
         "对团队开发毫无指导意义。"),
    ]
    gw, gy, gh = 3.87, 4.24, 2.5
    for i, (t, col, d, ex) in enumerate(gaps):
        x = 0.7 + i * (gw + 0.13)
        card(s, x, gy, gw, gh, radius=0.06)
        rect(s, x, gy, gw, 0.52, fill=col, rounded=True, radius=0.09)
        rect(s, x, gy + 0.26, gw, 0.26, fill=col)
        text(s, x + 0.3, gy, gw - 0.5, 0.52,
             [P([(str(i + 1) + "  " + t, 14.5, WHITE, True)])], anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.3, gy + 0.64, gw - 0.55, 0.62,
             [P([(d, 11, INK, False)], ls=1.1)])
        # 真实场景例子框
        ey, eh = gy + 1.28, gh - 1.42
        rect(s, x + 0.18, ey, gw - 0.36, eh, fill=RGBColor(0xF6,0xF8,0xFC),
             rounded=True, radius=0.06)
        text(s, x + 0.38, ey + 0.12, gw - 0.7, 0.28,
             [P([("真实场景", 10, col, True)])])
        text(s, x + 0.38, ey + 0.42, gw - 0.72, eh - 0.5,
             [P([(ex, 9.8, GRAY, False)], ls=1.16)])

    footer_clean(s, "01")
    return s


def build_p2(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第一章 · 背景、痛点与目标", "痛点深挖与破局目标", BLUE)

    # 统一需求场景（贯穿全篇的例子）
    rect(s, 0.7, 1.78, 11.93, 0.56, fill=NAVY, rounded=True, radius=0.1)
    rect(s, 0.7, 1.78, 0.14, 0.56, fill=ORANGE)
    text(s, 1.05, 1.78, 11.4, 0.56,
         [P([("统一需求场景   ", 12, ORANGE, True),
             ("为家庭端侧设备新增「人员存在感知」功能 —— 看普通 AI 直接生成会发生什么",
              12.5, INK_ON, False)])], anchor=MSO_ANCHOR.MIDDLE)

    # 两大痛点（真实症状 + 量化后果）
    pains = [
        ("工程质量之痛", "架构腐化 + 流程不合规", RED, [
            "普通 AI 在感知模块内直接 new 网络客户端拉云端模型、动态 malloc 特征缓存、绕过 HAL 直读寄存器",
            "后果①  模块间产生循环依赖，RAM 峰值 210KB → 290KB，超 256KB 端侧上限",
            "后果②  无单元测试、commit 仅写「fix」；CI 报 47 处告警、覆盖率 38%，被门禁打回返工",
        ]),
        ("设计失效之痛", "文档黑话，无法作契约", ORANGE, [
            "要一份可评审的感知子系统设计，AI 却交付 3 页 typedef 与回调指针（如 void(*on_data)(ctx*)）",
            "评审会开 2 小时，仍在争论「这个回调到底属于哪个模块」",
            "文档无法作为契约，拆分给感知/规划/执行子团队并行开发",
        ]),
    ]
    pw, py, ph = 5.9, 2.56, 2.55
    for i, (t, sub, col, its) in enumerate(pains):
        x = 0.7 + i * (pw + 0.13)
        card(s, x, py, pw, ph, radius=0.06)
        rect(s, x, py, 0.14, ph, fill=col)
        shape(s, MSO_SHAPE.OVAL, x + 0.32, py + 0.28, 0.46, 0.46,
              fill=RGBColor(0xFD, 0xE9, 0xE9) if col == RED else RGBColor(0xFF, 0xF1, 0xDC))
        text(s, x + 0.32, py + 0.28, 0.46, 0.46,
             [P([("!", 19, col, True)], align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.92, py + 0.24, pw - 1.1, 0.34, [P([(t, 15.5, INK, True)])])
        text(s, x + 0.92, py + 0.58, pw - 1.1, 0.3, [P([(sub, 11, col, True)])])
        bullets(s, x + 0.34, py + 1.02, pw - 0.6, 1.5, its,
                size=10.3, gap=6, marker="›", marker_color=col, ls=1.12)

    # 破局目标 banner（两目标）
    by = 5.38
    text(s, 0.7, by, 8, 0.3, [P([("破局目标", 14, GREEN, True),
         ("   从「能用（可用）」到「符合产业标准（可靠）」", 10.5, GRAY, False)])])
    goals = [
        ("快速借鉴", "用 AI 快速洞察、借鉴业界开源（Superpowers / OpenClaw）", TEAL),
        ("可靠落地", "用专业 Skill —— GC-SOP，把上面每一处问题在生成时约束住", GREEN),
    ]
    gw = 5.9
    for i, (t, d, col) in enumerate(goals):
        x = 0.7 + i * (gw + 0.13)
        card(s, x, by + 0.36, gw, 1.02, radius=0.08)
        rect(s, x, by + 0.36, 0.14, 1.02, fill=col)
        shape(s, MSO_SHAPE.OVAL, x + 0.32, by + 0.63, 0.48, 0.48, fill=RGBColor(0xE6, 0xF7, 0xF0))
        text(s, x + 0.32, by + 0.63, 0.48, 0.48,
             [P([("✓", 17, col, True)], align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.94, by + 0.48, gw - 1.1, 0.34, [P([(t, 14, INK, True)])])
        text(s, x + 0.94, by + 0.82, gw - 1.15, 0.5, [P([(d, 10.8, GRAY, False)], ls=1.08)])

    footer_clean(s, "02")
    return s


# ----------------------------------------------------------------------------
# 第二章
# ----------------------------------------------------------------------------
def build_p3(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第二章 · 解题思路与架构定义", "核心方法论与解决方案矩阵", TEAL)

    # 总方法论 三段式流程
    text(s, 0.7, 1.78, 6, 0.32, [P([("总方法论", 14, INK, True)])])
    steps = [("洞察先行", "借鉴业界最佳实践", BLUE),
             ("架构定义", "去黑话的顶层抽象", TEAL),
             ("规范驱动", "GC-SOP 约束执行", ORANGE)]
    fx, fw, fy, fh = 0.7, 3.7, 2.14, 0.72
    for i, (t, d, col) in enumerate(steps):
        x = fx + i * (fw + 0.42)
        ch = shape(s, MSO_SHAPE.CHEVRON, x, fy, fw, fh, fill=col)
        text(s, x + 0.2, fy, fw - 0.3, fh,
             [P([(t, 15, WHITE, True)]), P([(d, 10.5, INK_ON, False)], sb=1)],
             anchor=MSO_ANCHOR.MIDDLE)

    # 解决方案矩阵：两大支柱
    my = 3.15
    text(s, 0.7, my - 0.32, 8, 0.32, [P([("核心解决方案矩阵", 14, INK, True)])])
    pillars = [
        ("嵌入式 Harness 解决方案", "肉身 · 物理执行环境", BLUE,
         ["轻量化、事件驱动、资源可裁剪的端侧运行基座",
          "为 Agent 提供可落地的物理执行环境",
          "对齐弱算力 / 低延迟 / 高隐私的端侧约束"]),
        ("GC-SOP Skill 体系", "大脑 · 行为规范约束", ORANGE,
         ["将公司流程、端侧约束、编码规范写成可执行规则",
          "把「工程文化」编码为 AI 可复现的 Skill",
          "让生成过程始终运行在正确的轨道上"]),
    ]
    pw = 5.9
    for i, (t, sub, col, its) in enumerate(pillars):
        x = 0.7 + i * (pw + 0.13)
        card(s, x, my, pw, 2.05, radius=0.05)
        rect(s, x, my, pw, 0.62, fill=col, rounded=True, radius=0.07)
        rect(s, x, my + 0.32, pw, 0.3, fill=col)
        text(s, x + 0.3, my, pw - 0.5, 0.62,
             [P([(t, 15.5, WHITE, True), ("    " + sub, 10.5, INK_ON, False)])],
             anchor=MSO_ANCHOR.MIDDLE)
        bullets(s, x + 0.3, my + 0.82, pw - 0.6, 1.1, its, size=11.5, gap=6, marker_color=col)

    # 底部：核心闭环
    ly = 5.5
    rect(s, 0.7, ly, 11.93, 1.28, fill=NAVY, rounded=True, radius=0.06)
    text(s, 0.95, ly + 0.14, 5, 0.3, [P([("核心闭环逻辑", 13, ORANGE, True)])])
    # 三个节点 + 箭头
    node = [("Harness\n提供「肉身」", BLUE), ("GC-SOP\n提供「大脑约束」", ORANGE),
            ("AI 在正确轨道上\n生成可靠代码", GREEN)]
    nx, nw, nh, ny = 1.0, 3.15, 0.62, ly + 0.52
    for i, (t, col) in enumerate(node):
        x = nx + i * (nw + 0.62)
        r = rect(s, x, ny, nw, nh, fill=NAVY2, line=col, line_w=1.5, rounded=True, radius=0.12)
        lines = t.split("\n")
        text(s, x, ny, nw, nh,
             [P([(lines[0], 12, WHITE, True)], align=PP_ALIGN.CENTER),
              P([(lines[1], 10.5, INK_ON, False)], align=PP_ALIGN.CENTER, sb=1)],
             anchor=MSO_ANCHOR.MIDDLE)
        if i < 2:
            a = shape(s, MSO_SHAPE.RIGHT_ARROW, x + nw + 0.08, ny + 0.19, 0.46, 0.26, fill=ORANGE)
    footer_clean(s, "03")
    return s


def build_p4(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第二章 · 解题思路与架构定义", "深度洞察与架构定义实践", TEAL)

    # 左：双轨洞察
    text(s, 0.7, 1.78, 5, 0.32, [P([("双轨洞察", 14, INK, True),
         ("  思考者，而非复制者", 10.5, GRAY, False)])])
    tracks = [
        ("文章 / 论文洞察", "借鉴 Superpowers 的流程门禁理论、OpenClaw 的松耦合设计。", BLUE),
        ("源码级洞察", "深入三方源码，但摒弃照搬——结合家庭端侧（嵌入式）行业特点进行适配。", TEAL),
    ]
    ty = 2.18
    for t, d, col in tracks:
        card(s, 0.7, ty, 5.15, 1.28, radius=0.07)
        rect(s, 0.7, ty, 0.12, 1.28, fill=col)
        text(s, 0.98, ty + 0.16, 4.7, 0.35, [P([(t, 13.5, INK, True)])])
        text(s, 0.98, ty + 0.55, 4.75, 0.65, [P([(d, 11, GRAY, False)], ls=1.12)])
        ty += 1.42

    # 借力与演进
    card(s, 0.7, ty, 5.15, 1.34, fill=RGBColor(0xFF,0xF5,0xE8), line=ORANGE, radius=0.07)
    text(s, 0.98, ty + 0.14, 4.7, 0.32, [P([("借力与演进", 13.5, ORANGE, True)])])
    text(s, 0.98, ty + 0.5, 4.75, 0.75,
         [P([("发现原生 Superpowers 不满足公司流程要求 ", 11, INK, False),
             ("→ 触发 GC-SOP 进行专项设计约束。", 11, INK, True)], ls=1.12)])

    # 右：架构定义（去黑话化）—— 三子系统数据流
    ax = 6.1
    text(s, ax, 1.78, 6.5, 0.32, [P([("架构定义（去黑话化）", 14, INK, True),
         ("  输出符合人类阅读习惯的文档", 10.5, GRAY, False)])])
    card(s, ax, 2.18, 6.53, 2.55, radius=0.05)
    subs = [("感知子系统", "多源传感采集", BLUE),
            ("规划子系统", "实时策略生成", TEAL),
            ("执行子系统", "主动服务下发", GREEN)]
    bx, bw, bh, by = ax + 0.32, 1.72, 1.0, 2.95
    for i, (t, d, col) in enumerate(subs):
        x = bx + i * (bw + 0.2)
        r = rect(s, x, by, bw, bh, fill=NAVY2, line=col, line_w=1.5, rounded=True, radius=0.1)
        text(s, x, by + 0.16, bw, 0.55,
             [P([(t, 12.5, WHITE, True)], align=PP_ALIGN.CENTER)])
        text(s, x, by + 0.6, bw, 0.35,
             [P([(d, 9.5, INK_ON, False)], align=PP_ALIGN.CENTER)])
        if i < 2:
            shape(s, MSO_SHAPE.RIGHT_ARROW, x + bw + 0.02, by + 0.36, 0.18, 0.28, fill=ORANGE)
    text(s, ax + 0.32, by + 1.12, 5.9, 0.35,
         [P([("数据流：", 10.5, ORANGE, True),
             ("明确子系统划分、模块边界与数据流定义", 10.5, GRAY, False)])])
    text(s, ax + 0.32, 2.32, 5.9, 0.3,
         [P([("以「业务语言 + 标准视图」描述，而非代码堆砌", 10.5, GRAY, False)])])

    # 规范驱动 banner
    card(s, ax, 3.55 + 1.18, 6.53, 1.18, fill=RGBColor(0xEA,0xF2,0xFF), line=BLUE, radius=0.07)
    ry = 3.55 + 1.18
    text(s, ax + 0.3, ry + 0.14, 6.0, 0.32, [P([("规范驱动", 13.5, BLUE, True)])])
    text(s, ax + 0.3, ry + 0.5, 6.0, 0.6,
         [P([("严格规定代码开发必须与架构视图保持一致，按各子系统 SDD（软件设计说明书）进行详细设计。",
             11, INK, False)], ls=1.12)])

    footer_clean(s, "04")
    return s


def build_p_why(prs):
    """为什么是 GC-SOP：把第一章的痛点逐条映射到 GC-SOP 对策与「为什么有效」。"""
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第二章 · 解题思路与架构定义", "为什么是 GC-SOP：从痛点到确定性对策", TEAL)

    # 核心机理 banner
    rect(s, 0.7, 1.76, 11.93, 0.66, fill=NAVY, rounded=True, radius=0.08)
    rect(s, 0.7, 1.76, 0.14, 0.66, fill=ORANGE)
    text(s, 1.05, 1.76, 11.4, 0.66,
         [P([("核心机理   ", 12.5, ORANGE, True),
             ("GC-SOP 把「隐性规则」编译为「机器可执行门禁」并注入生成回路——在『生成时』预防，"
              "而非『评审后』补救（Shift-Left）。", 12, INK_ON, False)], ls=1.05)],
         anchor=MSO_ANCHOR.MIDDLE)

    # 列标题
    cols = [(0.92, 3.5, "痛点 · 真实场景"),
            (4.52, 2.95, "难点 · 为什么难解"),
            (7.57, 2.68, "GC-SOP 对策（Skill）"),
            (10.35, 2.18, "为什么有效")]
    hy = 2.58
    for cx, cw, ct in cols:
        text(s, cx, hy, cw, 0.3, [P([(ct, 11, GRAY, True)])])

    rows = [
        (RED,
         "新增功能随手引依赖、绕过分层，RAM 210KB→290KB 超 256KB 上限。",
         "端侧资源边界是隐性知识，AI 无从感知；人工 review 滞后且成本高。",
         "【架构防腐 Skill】注入资源预算表 + 依赖白名单，生成后自动估算 RAM/ROM 与依赖方向，超限即阻断。",
         "违规在生成时即被拦截，架构不再腐化。"),
        (BLUE,
         "架构文档 = 200+ 行函数指针，看不出子系统边界。",
         "AI 天生倾向堆实现细节，「顶层抽象」无统一标准、靠人订正不可复现。",
         "【文档去黑话 Skill】强制 4+1 视图 / UML + 业务语言，禁止粘贴实现代码充当设计。",
         "文档可评审、可当契约分派，评审提效。"),
        (ORANGE,
         "无单测、commit「fix」、CI 47 告警、覆盖率 38%，被门禁打回。",
         "公司门禁散落在文档与口口相传，AI 不知道、每人执行标准不一。",
         "【流程合规 Skill】把「零告警 / 覆盖率≥80% / commit 规范」写成生成规则并自动生成测试桩。",
         "一次通过门禁，返工大幅下降。"),
    ]
    ry, rh = 2.9, 1.22
    for i, (col, a, b, c, d) in enumerate(rows):
        y = ry + i * (rh + 0.08)
        card(s, 0.7, y, 11.93, rh, radius=0.05)
        rect(s, 0.7, y, 0.12, rh, fill=col)
        # 分隔线
        for sx in (4.42, 7.47, 10.25):
            rect(s, sx, y + 0.16, 0.01, rh - 0.32, fill=LINE)
        text(s, 0.92, y + 0.14, 3.42, rh - 0.24, [P([(a, 10, INK, False)], ls=1.14)])
        text(s, 4.52, y + 0.14, 2.85, rh - 0.24, [P([(b, 10, GRAY, False)], ls=1.14)])
        text(s, 7.57, y + 0.14, 2.6, rh - 0.24, [P([(c, 10, INK, False)], ls=1.14)])
        # 为什么有效（绿色收益）
        rect(s, 10.33, y + 0.13, 2.16, rh - 0.26, fill=RGBColor(0xE9, 0xF9, 0xF0),
             rounded=True, radius=0.08)
        text(s, 10.48, y + 0.2, 1.9, rh - 0.36,
             [P([(d, 10, GREEN, True)], ls=1.14)], anchor=MSO_ANCHOR.MIDDLE)

    footer_clean(s, "05")
    return s


# ----------------------------------------------------------------------------
# 第三章（模板骨架 —— 内容由使用者补充）
# ----------------------------------------------------------------------------
def placeholder(slide, x, y, w, h, hint, tag="内容占位"):
    box = rect(slide, x, y, w, h, fill=RGBColor(0xFB,0xFC,0xFE), rounded=True, radius=0.05)
    _dash(box, color=GRAY_L, w=1.25)
    text(slide, x + 0.25, y + 0.18, w - 0.5, 0.3,
         [P([("✎ " + tag, 10.5, ORANGE, True)])])
    text(slide, x + 0.25, y + 0.52, w - 0.5, h - 0.7,
         [P([(hint, 11, GRAY, False)], ls=1.18)], anchor=MSO_ANCHOR.TOP)
    return box


def tmpl_banner(slide):
    rect(slide, SW - 3.15, 0.66, 2.45, 0.4, fill=RGBColor(0xFF,0xF1,0xDC),
         rounded=True, radius=0.5)
    text(slide, SW - 3.15, 0.66, 2.45, 0.4,
         [P([("模板页 · 待补充内容", 10.5, ORANGE, True)], align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)


def build_p5_tmpl(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第三章 · GC-SOP 的实践、创新与拓展（重点）", "GC-SOP 体系全貌与核心创新（上）", ORANGE)
    tmpl_banner(s)

    # 区块一：GC-SOP 是什么
    text(s, 0.7, 1.8, 8, 0.32, [P([("① GC-SOP 是什么", 14, INK, True)])])
    placeholder(s, 0.7, 2.16, 11.93, 1.05,
                "定义占位：Golden Code Standard Operating Procedure —— 将「公司资产、工程文化、"
                "端侧约束」编码为 AI 可无限复现执行的体系化 Skill 集。（可在此展开一句话定位 + 价值主张）",
                tag="一句话定义")

    # 区块二：三大核心创新点（三卡片骨架）
    text(s, 0.7, 3.45, 8, 0.32, [P([("② 三大核心创新点", 14, INK, True)])])
    innov = [("架构防腐 Skill", ORANGE), ("流程合规 Skill", BLUE), ("文档去黑话 Skill", TEAL)]
    cw, cy, ch = 3.87, 3.85, 2.6
    for i, (t, col) in enumerate(innov):
        x = 0.7 + i * (cw + 0.13)
        card(s, x, cy, cw, ch, radius=0.06)
        rect(s, x, cy, cw, 0.6, fill=col, rounded=True, radius=0.08)
        rect(s, x, cy + 0.3, cw, 0.3, fill=col)
        text(s, x, cy, cw, 0.6, [P([("创新点 " + str(i + 1), 10.5, INK_ON, True)],
             align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
        text(s, x, cy + 0.66, cw, 0.36, [P([(t, 14, INK, True)], align=PP_ALIGN.CENTER)])
        placeholder(s, x + 0.18, cy + 1.08, cw - 0.36, ch - 1.26,
                    "补充：具体机制 / 强制检查项 / 触发条件 / 示例。",
                    tag="待补充")
    footer_clean(s, "06")
    return s


def build_p6_tmpl(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第三章 · GC-SOP 的实践、创新与拓展（重点）", "体系化 Skill 与实战案例（下）", ORANGE)
    tmpl_banner(s)

    # 实战案例 Before / After
    text(s, 0.7, 1.8, 9, 0.32, [P([("① 实战案例演示", 14, INK, True),
         ("   建议以「家庭环境感知」子系统为例", 10.5, GRAY, False)])])
    # 输入条
    rect(s, 0.7, 2.16, 11.93, 0.5, fill=NAVY, rounded=True, radius=0.1)
    text(s, 0.95, 2.16, 11.5, 0.5, [P([("输入示例：", 11.5, ORANGE, True),
         ("「我要感知客厅温湿度与人员存在」  —— 可在此替换为你的用例", 11.5, INK_ON, False)])],
         anchor=MSO_ANCHOR.MIDDLE)
    # 左右对比
    placeholder(s, 0.7, 2.8, 5.9, 1.85,
                "传统 AI（Before）：直接写一堆 Linux 驱动代码，不符合嵌入式 RTOS 流程，"
                "文档全是函数指针……（补充问题现象）", tag="Before · 传统 AI")
    ph = placeholder(s, 6.73, 2.8, 5.9, 1.85,
                "GC-SOP 驱动（After）：①【端侧架构 Skill】生成符合 Harness 接口的模块划分图；"
                "②【代码生成 Skill】按公司编码规范生成中间层适配代码；③ 自动生成单元测试与 HIL 测试桩。",
                tag="After · GC-SOP 驱动")

    # 关键数据展示（两卡片骨架）
    text(s, 0.7, 4.85, 9, 0.32, [P([("② 关键数据展示", 14, INK, True)])])
    kpis = [("代码规范符合率", "< 60%  →  > 90%", GREEN),
            ("架构文档评审时间", "缩短 50%", BLUE)]
    kw, ky, kh = 5.9, 5.22, 1.5
    for i, (t, v, col) in enumerate(kpis):
        x = 0.7 + i * (kw + 0.13)
        card(s, x, ky, kw, kh, radius=0.07)
        rect(s, x, ky, 0.14, kh, fill=col)
        text(s, x + 0.4, ky + 0.22, kw - 0.6, 0.34, [P([(t, 12.5, GRAY, True)])])
        text(s, x + 0.4, ky + 0.6, kw - 0.6, 0.7, [P([(v, 24, col, True)])])
        text(s, x + kw - 2.0, ky + 0.2, 1.8, 0.3,
             [P([("（示例数据·可替换）", 9, GRAY_L, False)], align=PP_ALIGN.RIGHT)])
    footer_clean(s, "07")
    return s


def build_p7_tmpl(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "第三章 · GC-SOP 的实践、创新与拓展（重点）", "产业拓展落地场景（0→1 与 历史资产）", ORANGE)
    tmpl_banner(s)

    scenes = [
        ("场景一：0→1 新项目孵化（绿地项目）", GREEN,
         "GC-SOP 全流程介入——AI 在约束下一次性生成符合公司基线的 Harness 适配层代码，"
         "从源头避免前期架构腐化。（补充：介入节点 / 产出物 / 收益）"),
        ("场景二：历史项目重生（棕地项目）", BLUE,
         "针对不符合流程、结构混乱的旧代码：AI 读取旧代码 → GC-SOP 生成「架构腐化体检报告」"
         "→ 自动规划重构路径并生成符合新规范的代码。（补充：巡检维度 / 重构策略）"),
    ]
    sy = 1.85
    for t, col, hint in scenes:
        card(s, 0.7, sy, 11.93, 1.72, radius=0.05)
        rect(s, 0.7, sy, 0.14, 1.72, fill=col)
        text(s, 1.02, sy + 0.16, 11.3, 0.36, [P([(t, 15, INK, True)])])
        placeholder(s, 1.02, sy + 0.58, 11.3, 1.0, hint, tag="场景内容待补充")
        sy += 1.86

    # 量化预期
    text(s, 0.7, 5.66, 6, 0.3, [P([("量化预期（行业基准·可替换）", 13, INK, True)])])
    kpis = [("编码 Agent 异常率", "下降 67%", ORANGE), ("PR 审查周期", "缩短 31.8%", PURPLE)]
    kw = 5.9
    for i, (t, v, col) in enumerate(kpis):
        x = 0.7 + i * (kw + 0.13)
        card(s, x, 6.02, kw, 0.82, radius=0.1)
        rect(s, x, 6.02, 0.12, 0.82, fill=col)
        text(s, x + 0.35, 6.02, 3.0, 0.82, [P([(t, 12.5, GRAY, True)])], anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + kw - 2.6, 6.02, 2.4, 0.82,
             [P([(v, 22, col, True)], align=PP_ALIGN.RIGHT)], anchor=MSO_ANCHOR.MIDDLE)
    footer_clean(s, "08")
    return s


# ----------------------------------------------------------------------------
# 总结页
# ----------------------------------------------------------------------------
def build_final(prs):
    s = slide_blank(prs)
    page_bg(s)
    header(s, "总结与范式意义", "范式转移与效能全景展望", PURPLE)

    # 上：范式意义
    text(s, 0.7, 1.75, 8, 0.3, [P([("范式意义的升华", 14, INK, True)])])
    para = [
        ("架构师的新角色", "不再是「写核心代码的人」，而是「定义约束、设计门禁、守护工程文化」的系统设计师。", BLUE),
        ("研发模式的跃迁", "从「Vibe Coding」（随性编码）转向「Spec-Driven & Rule-Constrained」（规范驱动开发）。", TEAL),
    ]
    pw = 5.9
    for i, (t, d, col) in enumerate(para):
        x = 0.7 + i * (pw + 0.13)
        card(s, x, 2.12, pw, 1.28, radius=0.06)
        rect(s, x, 2.12, 0.14, 1.28, fill=col)
        text(s, x + 0.4, 2.28, pw - 0.6, 0.36, [P([(t, 14.5, INK, True)])])
        text(s, x + 0.4, 2.68, pw - 0.7, 0.7, [P([(d, 11.5, GRAY, False)], ls=1.15)])

    # 下：KPI 看板
    text(s, 0.7, 3.62, 8, 0.3, [P([("效能全景数据 · KPI 看板", 14, INK, True)])])
    groups = [
        ("效率", BLUE, [("端侧 Agent 冷启动", "5.1×", "加速"),
                        ("整体研发效能", ">20%", "提升")]),
        ("质量", GREEN, [("代码覆盖率", "62%→89%", "提升"),
                         ("AI 代码规范符合率", ">90%", "达标")]),
        ("成本", ORANGE, [("测试维护成本", "-72%", "降低"),
                          ("回归测试周期", "天级", "压缩至")]),
    ]
    gw = 3.87
    gy = 4.0
    gh = 2.55
    for i, (gt, col, kpis) in enumerate(groups):
        x = 0.7 + i * (gw + 0.13)
        card(s, x, gy, gw, gh, radius=0.05)
        rect(s, x, gy, gw, 0.5, fill=col, rounded=True, radius=0.09)
        rect(s, x, gy + 0.25, gw, 0.25, fill=col)
        text(s, x, gy, gw, 0.5, [P([(gt, 14, WHITE, True)], align=PP_ALIGN.CENTER)],
             anchor=MSO_ANCHOR.MIDDLE)
        ky = gy + 0.66
        for (t, v, tail) in kpis:
            text(s, x + 0.32, ky, gw - 0.6, 0.3, [P([(t, 11, GRAY, True)])])
            text(s, x + 0.32, ky + 0.28, gw - 0.6, 0.55,
                 [P([(v, 27, col, True), ("  " + tail, 11, GRAY, False)])])
            ky += 0.9
            if tail == "加速" or tail == "提升" or True:
                pass
        rect(s, x + 0.32, gy + 1.55, gw - 0.64, 0.012, fill=LINE)

    # 收尾语 banner
    rect(s, 0.7, 6.75, 11.93, 0.12, fill=PURPLE, rounded=True, radius=0.5)
    footer_clean(s, "09")
    return s


def build_thanks(prs):
    s = slide_blank(prs)
    rect(s, 0, 0, SW, SH, fill=NAVY)
    decor_corner(s)
    rect(s, 1.0, 2.9, 0.7, 0.09, fill=ORANGE, rounded=True, radius=0.5)
    text(s, 1.0, 3.15, 11, 1.2, [P([("谢谢观看", 46, WHITE, True)])])
    text(s, 1.0, 4.25, 11, 0.6,
         [P([("用确定性流程约束不确定性生成 —— 迈向下一代 AI 工程化范式",
             15, GRAY_L, False)])])
    return s


# ----------------------------------------------------------------------------
def main():
    prs = Presentation()
    prs.slide_width = Emu(int(SW * EMU))
    prs.slide_height = Emu(int(SH * EMU))

    build_title(prs)
    build_agenda(prs)

    build_divider(prs, "01", "背景、痛点与目标",
                  "时代机遇 · 产业鸿沟 · 破局目标", BLUE)
    build_p1(prs)
    build_p2(prs)

    build_divider(prs, "02", "解题思路与架构定义",
                  "洞察先行 · 架构定义 · 规范驱动 · 痛点到对策", TEAL)
    build_p3(prs)
    build_p4(prs)
    build_p_why(prs)

    build_divider(prs, "03", "GC-SOP 的实践、创新与拓展",
                  "重点章节 · 以下 3 页为模板，内容由使用者补充", ORANGE)
    build_p5_tmpl(prs)
    build_p6_tmpl(prs)
    build_p7_tmpl(prs)

    build_divider(prs, "04", "总结与范式意义",
                  "范式转移 · 效能全景 KPI 看板", PURPLE)
    build_final(prs)
    build_thanks(prs)

    out = "Agent架构从洞察到工程化落地.pptx"
    prs.save(out)
    print("saved:", out, "slides:", len(prs.slides._sldIdLst))


if __name__ == "__main__":
    main()
