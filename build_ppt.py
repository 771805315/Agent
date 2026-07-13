# -*- coding: utf-8 -*-
"""
Agent 架构：从洞察到工程化落地 —— 对外汇报 PPT 生成器

设计目标
--------
* 全部使用 PowerPoint 原生形状 / 文本框 / 连接线绘制，生成的 .pptx **完全可编辑**
  （可直接在 PowerPoint / WPS 中修改文字、配色、图形、连线）。
* 现代科技风视觉体系，主线清晰：
    - A 线（端侧运行基座 / 载体）= 青色
    - B 线（GC-SOP 方法 / 大脑约束）= 橙色
    - 痛点 / 鸿沟 = 红色；收益 / 规则 / 解法 = 绿色 / 蓝色
* 依据给定大纲逐页落地（封面 + 目录 + P1~P8 + 封底）。

运行:  python3 build_ppt.py
输出:  Agent架构从洞察到工程化落地.pptx
"""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "Agent架构从洞察到工程化落地.pptx"

# ---------------------------------------------------------------------------
# 画布 / 字体
# ---------------------------------------------------------------------------
SW, SH = 13.333, 7.5          # 16:9 英寸
FONT = "微软雅黑"              # Windows / WPS 通用中文字体（Linux 渲染时自动回退）

# ---------------------------------------------------------------------------
# 调色板（现代科技风，浅底，利于对外投影阅读）
# ---------------------------------------------------------------------------
BG      = RGBColor(0xF4, 0xF7, 0xFB)   # 页面浅底
NAVY    = RGBColor(0x10, 0x27, 0x4A)   # 深蓝（标题带 / 封面底）
NAVY2   = RGBColor(0x1B, 0x36, 0x60)   # 次深蓝
INK     = RGBColor(0x1B, 0x24, 0x35)   # 主文字
GRAY    = RGBColor(0x5C, 0x68, 0x7B)   # 次文字
GRAY_L  = RGBColor(0x94, 0xA0, 0xB2)   # 弱文字
LINE    = RGBColor(0xD5, 0xDD, 0xEA)   # 分隔 / 边框
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
INK_ON  = RGBColor(0xE7, 0xEE, 0xFA)   # 深底上的浅字

BLUE    = RGBColor(0x2D, 0x6C, 0xDF)   # 主蓝
BLUE_BG = RGBColor(0xE7, 0xEF, 0xFD)
TEAL    = RGBColor(0x0E, 0xA5, 0x9A)   # A 线：青（载体 / 端侧基座）
TEAL_BG = RGBColor(0xDD, 0xF3, 0xF0)
ORANGE  = RGBColor(0xE8, 0x7A, 0x0C)   # B 线：橙（方法 / GC-SOP）
ORANGE_BG = RGBColor(0xFD, 0xEF, 0xDA)
RED     = RGBColor(0xD6, 0x45, 0x45)   # 痛点 / 鸿沟
RED_BG  = RGBColor(0xFB, 0xE7, 0xE7)
GREEN   = RGBColor(0x1F, 0xA9, 0x5F)   # 收益 / 规则 / 解法
GREEN_BG = RGBColor(0xE2, 0xF5, 0xEA)
PURPLE  = RGBColor(0x6E, 0x56, 0xD6)
PURPLE_BG = RGBColor(0xEC, 0xE8, 0xFB)

# 面板配色元组 (fill, line, text)
P_CARD   = (WHITE,   LINE,   INK)
P_BLUE   = (BLUE_BG, BLUE,   INK)
P_TEAL   = (TEAL_BG, TEAL,   INK)
P_ORANGE = (ORANGE_BG, ORANGE, INK)
P_RED    = (RED_BG,  RED,    RGBColor(0xA5, 0x2A, 0x2A))
P_GREEN  = (GREEN_BG, GREEN, RGBColor(0x14, 0x6C, 0x3D))
P_PURPLE = (PURPLE_BG, PURPLE, INK)
P_GRAY   = (RGBColor(0xEC, 0xF0, 0xF6), LINE, INK)
# 实心强调
S_NAVY   = (NAVY,   NAVY,   WHITE)
S_BLUE   = (BLUE,   BLUE,   WHITE)
S_TEAL   = (TEAL,   TEAL,   WHITE)
S_ORANGE = (ORANGE, ORANGE, WHITE)
S_GREEN  = (GREEN,  GREEN,  WHITE)


# ===========================================================================
# 底层辅助
# ===========================================================================
def _set_run(run, text, size, color, bold=False, italic=False, name=FONT):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def _no_shadow(shape):
    shape.shadow.inherit = False


def rect(slide, x, y, w, h, fill=None, line=None, line_w=1.25,
         rounded=True, radius=0.10, mso=None, dash=None):
    if mso is None:
        mso = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sp = slide.shapes.add_shape(mso, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
        if dash:
            ln = sp.line._get_or_add_ln()
            d = ln.makeelement(qn("a:prstDash"), {"val": dash})
            ln.append(d)
    _no_shadow(sp)
    if mso == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp


def set_text(shape, lines, size=12, color=INK, bold=False,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
             line_spacing=1.0, name=FONT, mleft=0.06, mtop=0.03):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(mleft)
    tf.margin_right = Inches(mleft)
    tf.margin_top = Inches(mtop)
    tf.margin_bottom = Inches(mtop)
    if isinstance(lines, str):
        lines = [lines]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        # 每段可用元组覆盖 (text, size, color, bold)
        if isinstance(ln, (tuple, list)):
            txt = ln[0]
            sz = ln[1] if len(ln) > 1 and ln[1] else size
            col = ln[2] if len(ln) > 2 and ln[2] else color
            bd = ln[3] if len(ln) > 3 else bold
        else:
            txt, sz, col, bd = ln, size, color, bold
        run = p.add_run()
        _set_run(run, txt, sz, col, bd)
    return shape


def anchors(x, y, w, h):
    return {
        "x": x, "y": y, "w": w, "h": h,
        "cx": x + w / 2, "cy": y + h / 2,
        "l": (x, y + h / 2), "r": (x + w, y + h / 2),
        "t": (x + w / 2, y), "b": (x + w / 2, y + h),
        "tl": (x, y), "tr": (x + w, y), "bl": (x, y + h), "br": (x + w, y + h),
    }


def node(slide, x, y, w, h, text, pal=P_CARD, size=12, bold=False,
         rounded=True, radius=0.12, mso=None, align=PP_ALIGN.CENTER,
         line_w=1.4, line_spacing=1.0, anchor=MSO_ANCHOR.MIDDLE):
    fill, ln, tcol = pal
    sp = rect(slide, x, y, w, h, fill, ln, line_w, rounded, radius, mso)
    set_text(sp, text, size, tcol, bold, align, anchor, line_spacing)
    d = anchors(x, y, w, h)
    d["sp"] = sp
    return d


def arrow(slide, p1, p2, color=BLUE, width=1.75, dashed=False,
          head=True, tail=False):
    cxn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(p1[0]), Inches(p1[1]), Inches(p2[0]), Inches(p2[1]))
    cxn.line.color.rgb = color
    cxn.line.width = Pt(width)
    ln = cxn.line._get_or_add_ln()
    if dashed:
        ln.append(ln.makeelement(qn("a:prstDash"), {"val": "dash"}))
    if tail:
        ln.append(ln.makeelement(qn("a:headEnd"),
                                 {"type": "triangle", "w": "med", "len": "med"}))
    if head:
        ln.append(ln.makeelement(qn("a:tailEnd"),
                                 {"type": "triangle", "w": "med", "len": "med"}))
    _no_shadow(cxn)
    return cxn


def connect(slide, a, b, sa="b", sb="t", color=BLUE, width=1.75,
            dashed=False, head=True, tail=False):
    arrow(slide, a[sa], b[sb], color, width, dashed, head, tail)


def textbox(slide, x, y, w, h, lines, size=12, color=INK, bold=False,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text(tb, lines, size, color, bold, align, anchor, line_spacing,
             mleft=0.02, mtop=0.02)
    return tb


def bullets(slide, x, y, w, h, items, gap=1.12, base=12, color=INK):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_top = Inches(0.02)
    prefixes = {0: "● ", 1: "   ▪ ", 2: "      · "}
    for i, it in enumerate(items):
        lvl, txt = it[0], it[1]
        col = it[2] if len(it) > 2 and it[2] else color
        sz = it[3] if len(it) > 3 and it[3] else base
        bd = it[4] if len(it) > 4 else False
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = gap
        p.space_after = Pt(3)
        run = p.add_run()
        _set_run(run, prefixes.get(lvl, "") + txt, sz, col, bd)
    return tb


def slide_bg(slide, color=BG):
    rect(slide, -0.06, -0.06, SW + 0.12, SH + 0.12, color, None, rounded=False)


def header(slide, tag, title, argument):
    """标准内容页页眉：深蓝标题带 + 页码徽标 + 标题 + 论点。"""
    rect(slide, -0.06, -0.06, SW + 0.12, 1.28, NAVY, None, rounded=False)
    rect(slide, 0, 1.22, SW, 0.055, ORANGE, None, rounded=False)  # 橙色强调下划线
    b = rect(slide, 0.42, 0.30, 1.0, 0.62, ORANGE, None, rounded=True, radius=0.28)
    set_text(b, tag, 22, WHITE, True)
    textbox(slide, 1.62, 0.20, 11.4, 0.55,
            title, 23, WHITE, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    textbox(slide, 1.64, 0.74, 11.5, 0.42,
            [("论点：" + argument, 12.5, INK_ON, False)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def evidence(slide, items, x=0.5, y=6.28, w=12.33, h=0.92, title="落地佐证（真实）"):
    rect(slide, x, y, w, h, RGBColor(0xEE, 0xF6, 0xF0), GREEN, 1.25,
         rounded=True, radius=0.06)
    tag = rect(slide, x + 0.14, y + 0.16, 1.5, 0.42, GREEN, None,
               rounded=True, radius=0.3)
    set_text(tag, "✓ 落地佐证", 12, WHITE, True)
    textbox(slide, x + 1.78, y + 0.06, w - 1.95, h - 0.12,
            items, 11, INK, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.06)


def legend(slide, x, y):
    """A 线 / B 线图例。"""
    chips = [("A 线 · 端侧运行基座（载体）", TEAL),
             ("B 线 · GC-SOP 方法（大脑约束）", ORANGE)]
    for i, (t, c) in enumerate(chips):
        cx = x + i * 4.7
        rect(slide, cx, y + 0.05, 0.28, 0.28, c, None, rounded=True, radius=0.3)
        textbox(slide, cx + 0.36, y - 0.02, 4.3, 0.42,
                [(t, 11.5, INK_ON if False else INK, True)],
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


# ===========================================================================
# 幻灯片
# ===========================================================================
def new_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])  # 空白版式
    return s


def cover(prs):
    s = new_slide(prs)
    rect(s, -0.06, -0.06, SW + 0.12, SH + 0.12, NAVY, None, rounded=False)
    rect(s, 0, 0, SW, 2.0, NAVY2, None, rounded=False)
    # 装饰
    rect(s, 10.4, -0.5, 3.6, 3.0, RGBColor(0x14, 0x30, 0x58), None, rounded=False)
    rect(s, 0, 6.9, SW, 0.6, RGBColor(0x0B, 0x1D, 0x39), None, rounded=False)
    rect(s, 1.1, 2.55, 0.18, 2.05, ORANGE, None, rounded=False)  # 竖条强调

    textbox(s, 1.5, 2.35, 11.0, 1.15,
            [("Agent 架构：从洞察到工程化落地", 40, WHITE, True)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, 1.55, 3.7, 10.8, 0.9,
            [("用一套 AI 工程化方法（GC-SOP），", 17, INK_ON, False),
             ("把一个家庭端侧 Agent 框架可靠地造出来并落地。", 17, INK_ON, False)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15)

    band = rect(s, 1.5, 4.95, 8.6, 0.72, ORANGE, None, rounded=True, radius=0.14)
    set_text(band, "核心亮点：用确定性流程约束不确定性生成", 18, WHITE, True,
             PP_ALIGN.CENTER)

    # 图例
    for i, (t, c) in enumerate([("A 线 · 端侧运行基座（载体 · 肉身）", TEAL),
                                ("B 线 · GC-SOP 方法（大脑约束）", ORANGE)]):
        yy = 5.95 + i * 0.5
        rect(s, 1.55, yy, 0.3, 0.3, c, None, rounded=True, radius=0.3)
        textbox(s, 1.98, yy - 0.04, 8.0, 0.42,
                [(t, 13, INK_ON, False)],
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    textbox(s, 1.5, 7.0, 8.0, 0.4,
            [("对外分享  |  主线：确定性流程（GC-SOP）× 确定性执行环境（端侧基座）", 11.5,
              GRAY_L, False)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def agenda(prs):
    s = new_slide(prs)
    slide_bg(s)
    rect(s, -0.06, -0.06, SW + 0.12, 1.28, NAVY, None, rounded=False)
    rect(s, 0, 1.22, SW, 0.055, ORANGE, None, rounded=False)
    textbox(s, 0.5, 0.2, 11.0, 0.95, [("目录 · 四幕主线", 26, WHITE, True)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    acts = [
        ("第一幕", "背景、痛点与目标", "P1 从产业诉求到开发鸿沟\nP2 根因深挖与破局目标", BLUE),
        ("第二幕", "解题思路与架构定义", "P3 核心方法论与解决方案矩阵\nP4 深度洞察与架构定义实践", TEAL),
        ("第三幕", "GC-SOP 实践 · 创新 · 拓展", "P5 体系全貌与核心创新（上）\nP6 体系化规则与实战案例（下）\nP7 产业拓展落地场景", ORANGE),
        ("第四幕", "总结与范式意义", "P8 范式转移与效能全景展望", PURPLE),
    ]
    x0, y0, w, h, gap = 0.6, 1.75, 5.95, 2.35, 0.35
    for i, (t, sub, body, c) in enumerate(acts):
        cx = x0 + (i % 2) * (w + gap)
        cy = y0 + (i // 2) * (h + 0.35)
        card = rect(s, cx, cy, w, h, WHITE, LINE, 1.25, rounded=True, radius=0.05)
        rect(s, cx, cy, 0.16, h, c, None, rounded=False)
        tag = rect(s, cx + 0.35, cy + 0.28, 1.4, 0.55, c, None, rounded=True, radius=0.2)
        set_text(tag, t, 17, WHITE, True)
        textbox(s, cx + 1.95, cy + 0.24, w - 2.2, 0.6,
                [(sub, 16, INK, True)], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        textbox(s, cx + 0.4, cy + 1.05, w - 0.7, h - 1.2,
                [(ln, 13, GRAY, False) for ln in body.split("\n")],
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.25)


def p1(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P1", "从产业诉求到开发鸿沟",
           "业界 Agent 框架繁荣，我们要做符合家庭端侧诉求的框架——但用 AI 开发时遇到开发鸿沟，正是 GC-SOP 的切入点。")

    # 左栏文案
    bullets(s, 0.45, 1.5, 3.95, 4.6, [
        (0, "业界：Agent 框架繁荣，通用能力空前", BLUE, 12.5, True),
        (0, "我们的业务诉求", TEAL, 12.5, True),
        (1, "资源约束：弱算力 / 低延迟 / 高隐私", INK, 11.5),
        (1, "能力诉求：感知→规划→执行 主动闭环", INK, 11.5),
        (0, "转折：用 AI 开发框架时的三大鸿沟", RED, 12.5, True),
        (1, "架构腐化 · 流程不合规 · 文档失真", INK, 11.5),
        (0, "鸿沟不解，诉求无从落地 → 引出 GC-SOP", ORANGE, 12.5, True),
    ], gap=1.18)

    # 右侧流程图
    A = node(s, 6.9, 1.5, 4.0, 0.5, "业界 Agent 框架繁荣（社区动辄几十万关注）",
             P_BLUE, 11.5)
    B = node(s, 6.7, 2.28, 4.4, 0.62,
             "我们的业务诉求\n符合家庭端侧产业诉求的 Agent 框架", P_TEAL, 11.5, True,
             line_spacing=1.0)
    B1 = node(s, 11.25, 2.02, 1.85, 0.55, "资源约束\n弱算力/低延迟/高隐私", P_TEAL, 9.5)
    B2 = node(s, 11.25, 2.66, 1.85, 0.55, "能力诉求\n感知→规划→执行", P_TEAL, 9.5)
    C = node(s, 6.7, 3.32, 4.4, 0.6, "用 AI 开发时遇到三大开发鸿沟",
             S_ORANGE, 12.5, True)
    D1 = node(s, 4.65, 4.35, 2.45, 0.72, "架构腐化\nAI 随意引依赖", P_RED, 10.5, True)
    D2 = node(s, 7.45, 4.35, 2.45, 0.72, "流程不合规\n风格/测试不符规范", P_RED, 10.5, True)
    D3 = node(s, 10.25, 4.35, 2.45, 0.72, "文档失真\n满是黑话与代码细节", P_RED, 10.5, True)
    E = node(s, 6.55, 5.45, 4.7, 0.6, "引出 GC-SOP：把流程编码成 AI 可执行的规则",
             S_GREEN, 12.5, True)

    connect(s, A, B, color=BLUE)
    arrow(s, B["r"], B1["l"], color=TEAL, width=1.4)
    arrow(s, B["r"], B2["l"], color=TEAL, width=1.4)
    connect(s, B, C, color=TEAL)
    for D in (D1, D2, D3):
        arrow(s, C["b"], D["t"], color=RED, width=1.5)
    for D in (D1, D2, D3):
        arrow(s, D["b"], E["t"], color=GREEN, width=1.5)

    evidence(s, [
        ("端侧硬指标：框架内存 <5MB、处理延迟 <100ms，通用框架塞不进家庭设备；", 11, INK),
        ("真实工程硬约束（老编译器兼容 / 提交前强制格式化 / 覆盖率硬指标 / 分层单向依赖）AI 不会自觉遵守。", 11, INK),
    ])


def p2(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P2", "根因深挖与破局目标",
           "根因不是“AI 不行”，而是“生成不可控 + 流程未编码”——AI 随性生成，公司流程没写成 AI 可执行规则。")

    R = node(s, 0.6, 2.55, 2.5, 1.15,
             "共同根因\n生成过程缺乏\n确定性约束", S_NAVY, 13, True, line_spacing=1.05)
    pains = [
        (1.72, "架构腐化\n无边界约束"),
        (3.05, "流程不合规\n规范未编码"),
        (4.38, "文档失真\n无契约约束"),
    ]
    rules = [
        (1.72, "架构防腐规则"),
        (3.05, "流程合规规则"),
        (4.38, "文档去黑话规则"),
    ]
    pn, rn = [], []
    for (yy, t) in pains:
        pn.append(node(s, 3.55, yy, 2.8, 1.0, t, P_RED, 11.5, True))
    for (yy, t) in rules:
        rn.append(node(s, 6.75, yy, 3.0, 1.0, t, P_GREEN, 12.5, True))
    T = node(s, 10.1, 2.55, 2.8, 1.15,
             "破局目标\n快速借鉴 × 可靠落地\n= GC-SOP", S_ORANGE, 13, True,
             line_spacing=1.05)

    for p in pn:
        arrow(s, R["r"], p["l"], color=NAVY, width=1.5)
    for p, r in zip(pn, rn):
        arrow(s, p["r"], r["l"], color=RED, width=1.6)
    for r in rn:
        arrow(s, r["r"], T["l"], color=GREEN, width=1.6)

    # 破局两句
    textbox(s, 3.55, 5.5, 6.2, 0.7, [
        ("快速借鉴：用 AI 对开源快速洞察借鉴（保留生产力）；", 11.5, GRAY),
        ("可靠落地：GC-SOP 把流程/规范/约束编码成 AI 可重复执行的规则（给 AI 上轨道）。", 11.5, GRAY),
    ], line_spacing=1.15)

    evidence(s, [
        ("真实硬约束当“正解”：老编译器兼容（须用项目封装文件接口）/ 提交前强制格式化 / 覆盖率硬指标 / 分层单向依赖；", 10.5, INK),
        ("这些约束一直在公司文档里，但 AI 不会主动读、主动守——GC-SOP 的本质是把它们“编码成必须执行的步骤”。", 10.5, INK),
    ])


def p3(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P3", "核心方法论与解决方案矩阵",
           "两大武器——端侧运行基座（肉身）+ GC-SOP（大脑约束）；总方法论：洞察先行 → 架构定义 → 规范驱动。")

    # 大脑面板（B 线）
    rect(s, 0.5, 1.55, 4.35, 4.15, ORANGE_BG, ORANGE, 1.4, rounded=True, radius=0.05)
    t1 = rect(s, 0.5, 1.55, 4.35, 0.55, ORANGE, None, rounded=True, radius=0.1)
    set_text(t1, "GC-SOP 规则体系（大脑约束）", 13.5, WHITE, True)
    br = []
    for i, t in enumerate(["架构防腐规则\n分层 / 资源边界",
                           "流程合规规则\n编译 / 覆盖率 / 格式",
                           "文档去黑话规则\n业务语言 / 架构图"]):
        br.append(node(s, 0.75, 2.3 + i * 1.08, 3.85, 0.92, t, P_ORANGE, 12, True))

    # 肉身面板（A 线）
    rect(s, 8.48, 1.55, 4.35, 4.15, TEAL_BG, TEAL, 1.4, rounded=True, radius=0.05)
    t2 = rect(s, 8.48, 1.55, 4.35, 0.55, TEAL, None, rounded=True, radius=0.1)
    set_text(t2, "端侧运行基座（肉身）", 13.5, WHITE, True)
    bd = []
    for i, t in enumerate(["五层可裁剪架构", "事件驱动", "资源可裁剪"]):
        bd.append(node(s, 8.73, 2.3 + i * 1.08, 3.85, 0.92, t, P_TEAL, 12.5, True))

    AI = node(s, 5.35, 3.1, 2.6, 1.05, "AI 生成代码", S_BLUE, 15, True)

    arrow(s, (4.85, 3.62), AI["l"], color=ORANGE, width=2.2)
    textbox(s, 4.8, 3.0, 1.2, 0.4, [("约束规则", 9.5, ORANGE, True)], align=PP_ALIGN.CENTER)
    arrow(s, AI["r"], (8.48, 3.62), color=TEAL, width=2.2)
    textbox(s, 7.9, 3.0, 1.2, 0.4, [("落地到", 9.5, TEAL, True)], align=PP_ALIGN.CENTER)
    # 腐化信号回流（虚线，从肉身底 -> 大脑底）
    arrow(s, (10.6, 5.7), (2.65, 5.7), color=GRAY, width=1.6, dashed=True)
    textbox(s, 5.0, 5.72, 3.4, 0.35, [("腐化信号回流", 9.5, GRAY, True)], align=PP_ALIGN.CENTER)

    evidence(s, [
        ("运行基座已落地五层架构：基础设施层 / 服务层 / Agent 层 / 编排层 / SDK 接口层，共十几个真实模块（非 PPT 概念图）。", 11, INK),
    ], y=6.32, h=0.82)


def p4(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P4", "深度洞察与架构定义实践",
           "洞察重心从“看清静态零件”上移到“验证系统不变量”——我们是思考者，不是复制者。")

    # 左：洞察对象变化
    rect(s, 0.5, 1.5, 5.5, 0.5, NAVY, None, rounded=True, radius=0.1)
    set_text(rect(s, 0.5, 1.5, 5.5, 0.5, NAVY, None, rounded=True, radius=0.1),
             "洞察对象的变化", 13, WHITE, True)
    past = node(s, 0.55, 2.15, 5.4, 0.95,
                "过去 · 考古式挖掘：关注“存量”（怎么写/逻辑）\n线性、确定性", P_GRAY, 11.5)
    now = node(s, 0.55, 3.25, 5.4, 0.95,
               "现在 · 气象式推演：关注“增量与突变”（如何演化/何时故障）\n并发、概率性", P_BLUE, 11.5)
    div = node(s, 0.55, 4.35, 5.4, 0.85,
               "分水岭：重心上移到“验证契约与不变量”\n（分层单向依赖 / 资源边界＝GC-SOP 防腐哲学基础）",
               S_ORANGE, 11.5, True)
    arrow(s, past["b"], now["t"], color=BLUE, width=1.6)
    arrow(s, now["b"], div["t"], color=ORANGE, width=1.6)

    # 右：感知→规划→执行 主动闭环
    rect(s, 6.35, 1.5, 6.45, 0.5, TEAL, None, rounded=True, radius=0.1)
    set_text(rect(s, 6.35, 1.5, 6.45, 0.5, TEAL, None, rounded=True, radius=0.1),
             "主动服务闭环：感知 → 规划 → 执行", 13, WHITE, True)
    S_ = node(s, 6.5, 3.15, 1.95, 1.0, "感知子系统\nIoT 设备\n温湿度/门锁/灯/窗帘", P_TEAL, 10)
    P_ = node(s, 8.75, 3.15, 1.9, 1.0, "规划子系统\n两级意图路由\n+ 任务编排", P_BLUE, 10)
    E_ = node(s, 10.9, 3.15, 1.9, 1.0, "执行子系统\n推理循环\n+ 工具调用", P_PURPLE, 10)
    Tg = node(s, 8.75, 2.05, 1.9, 0.7, "触发器\n定时 / 事件", S_ORANGE, 10.5, True)
    connect(s, S_, P_, "r", "l", color=TEAL, width=1.8)
    connect(s, P_, E_, "r", "l", color=BLUE, width=1.8)
    arrow(s, E_["b"], S_["b"], color=PURPLE, width=1.6)  # 事件回流
    textbox(s, 8.3, 4.2, 2.6, 0.35, [("事件回流", 9.5, PURPLE, True)], align=PP_ALIGN.CENTER)
    arrow(s, Tg["b"], P_["t"], color=ORANGE, width=1.6)
    textbox(s, 6.5, 2.15, 2.1, 0.5, [("自主触发", 9.5, ORANGE, True)], align=PP_ALIGN.CENTER)

    evidence(s, [
        ("真实：感知＝已接入 IoT 设备（灯/插座/温湿度/门锁/窗帘，标准协议）；规划＝两级意图路由+编排引擎；执行＝推理循环+工具管线；", 10.5, INK),
        ("闭环实例：用户没说话，温度超阈值→事件触发→规划→关窗帘（已落地身份隔离与多用户）。", 10.5, INK),
    ])


def p5(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P5", "GC-SOP 体系全貌与核心创新（上）",
           "GC-SOP＝把研发流程+编码规范+端侧约束编码成 AI 可重复执行的规则集；不是提示词，是从需求到交付的流水线。")

    # IPD 研发流程
    rect(s, 0.5, 1.5, 1.35, 0.65, NAVY, None, rounded=True, radius=0.12)
    set_text(rect(s, 0.5, 1.5, 1.35, 0.65, NAVY, None, rounded=True, radius=0.12),
             "研发\n流程", 11, WHITE, True)
    ipd = ["需求澄清", "设计串讲", "编码", "集成验证", "质量检查/重构"]
    ipd_n = []
    for i, t in enumerate(ipd):
        ipd_n.append(node(s, 2.05 + i * 2.18, 1.5, 2.0, 0.65, t, P_GRAY, 11.5, True))

    # GC-SOP 流水线（7 阶段）
    rect(s, 0.5, 3.0, 1.35, 0.8, ORANGE, None, rounded=True, radius=0.12)
    set_text(rect(s, 0.5, 3.0, 1.35, 0.8, ORANGE, None, rounded=True, radius=0.12),
             "GC-SOP\n流水线", 11, WHITE, True)
    sop = [
        "①需求澄清\n+代码现状分析", "②技术方案\n设计", "③测试用例\n设计",
        "④任务拆解\n≤500行/阶段", "⑤编码实现\n子任务执行",
        "⑥增量扫描\n起始基线", "⑦增量修复\n+代码检视",
    ]
    sop_n = []
    for i, t in enumerate(sop):
        sop_n.append(node(s, 2.05 + i * 1.56, 3.0, 1.44, 0.8, t, P_ORANGE, 9, True,
                          line_spacing=1.0))
    for i in range(len(sop_n) - 1):
        connect(s, sop_n[i], sop_n[i + 1], "r", "l", color=ORANGE, width=1.4)
    # 对齐虚线
    for ii, si in [(0, 0), (1, 1), (2, 4), (4, 6)]:
        arrow(s, ipd_n[ii]["b"], sop_n[si]["t"], color=GRAY_L, width=1.1, dashed=True)
    # 修复闭环 S7 -> S5
    arrow(s, sop_n[6]["b"], sop_n[4]["b"], color=GREEN, width=1.5)
    textbox(s, 8.0, 3.9, 2.6, 0.32, [("增量修复闭环", 9, GREEN, True)], align=PP_ALIGN.CENTER)

    # 三大约束创新
    rect(s, 0.5, 4.55, 12.33, 0.42, None, None)
    textbox(s, 0.5, 4.5, 5.0, 0.4, [("三大约束创新", 13, INK, True)], align=PP_ALIGN.LEFT)
    innov = [
        ("架构防腐", "方案评审(多选) + 微重构 + 通用性分级短板原则", TEAL),
        ("流程合规", "生成前穷举规范 + 生成后逐行验证 + 静态扫描", BLUE),
        ("文档去黑话", "技术方案模板 + 代码现状分析 + 结构化交付目录", PURPLE),
    ]
    for i, (h, body, c) in enumerate(innov):
        cx = 0.5 + i * 4.16
        card = rect(s, cx, 4.95, 3.95, 1.15, WHITE, c, 1.4, rounded=True, radius=0.06)
        rect(s, cx, 4.95, 3.95, 0.4, c, None, rounded=True, radius=0.1)
        set_text(rect(s, cx, 4.95, 3.95, 0.4, c, None, rounded=True, radius=0.1),
                 h, 12, WHITE, True)
        textbox(s, cx + 0.15, 5.42, 3.65, 0.65, [(body, 10.5, INK)],
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)

    evidence(s, [
        ("真实：编排器一条指令启动全流程、可跳步、可消费中间产物；编码规范与端侧框架同源（同一套公司 C++ 规范）——方法与载体同源。", 10.5, INK),
    ], y=6.3, h=0.82)


def p6(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P6", "体系化规则与实战案例（下）",
           "Before/After 对比 + 真实交付件，证明 GC-SOP 输出“可消费、可追溯、双友好（AI+人）”。")

    # Before
    rect(s, 0.5, 1.55, 4.1, 4.55, RED_BG, RED, 1.4, rounded=True, radius=0.04)
    set_text(rect(s, 0.5, 1.55, 4.1, 0.55, RED, None, rounded=True, radius=0.1),
             "Before · 随性生成（盲盒抽卡）", 12.5, WHITE, True)
    b1 = node(s, 0.85, 2.35, 3.4, 0.7, "需求", P_CARD, 12)
    b2 = node(s, 0.85, 3.35, 3.4, 0.7, "直接生成代码", P_RED, 12, True)
    b3 = node(s, 0.85, 4.35, 3.4, 1.0, "无设计件 / 无测试件 / 无追溯", P_RED, 12, True)
    connect(s, b1, b2, color=RED)
    connect(s, b2, b3, color=RED)

    # 转换箭头
    arrow(s, (4.7, 3.8), (5.35, 3.8), color=ORANGE, width=2.6)
    textbox(s, 4.55, 3.25, 1.0, 0.5, [("GC-SOP", 9.5, ORANGE, True), ("约束", 9.5, ORANGE, True)],
            align=PP_ALIGN.CENTER)

    # After
    rect(s, 5.45, 1.55, 7.35, 4.55, GREEN_BG, GREEN, 1.4, rounded=True, radius=0.04)
    set_text(rect(s, 5.45, 1.55, 7.35, 0.55, GREEN, None, rounded=True, radius=0.1),
             "After · GC-SOP 流水线（七阶段结构化交付件）", 12.5, WHITE, True)
    steps = [
        "需求", "需求澄清\n用户故事+流程图", "技术方案\n含选型对比",
        "测试用例\n设计", "任务拆解\n+起始基线标记", "编码+增量扫描\n+修复闭环",
    ]
    an = []
    xs = [5.7, 7.35, 9.0, 10.65, 5.7, 7.35]
    positions = [(5.7, 2.35), (7.55, 2.35), (9.4, 2.35), (11.25, 2.35),
                 (6.6, 3.55), (9.4, 3.55)]
    # 简化为两行链
    row1 = ["需求", "需求澄清\n用户故事+流程图", "技术方案\n含选型对比", "测试用例设计"]
    row2 = ["任务拆解\n+起始基线", "编码实现\n子任务执行", "增量扫描+修复\n闭环"]
    r1n = []
    for i, t in enumerate(row1):
        pal = P_CARD if i == 0 else P_GREEN
        r1n.append(node(s, 5.7 + i * 1.78, 2.4, 1.65, 0.85, t, pal, 9.5, True))
    for i in range(len(r1n) - 1):
        connect(s, r1n[i], r1n[i + 1], "r", "l", color=GREEN, width=1.4)
    r2n = []
    for i, t in enumerate(row2):
        r2n.append(node(s, 5.7 + i * 1.78, 3.7, 1.65, 0.85, t, P_GREEN, 9.5, True))
    for i in range(len(r2n) - 1):
        connect(s, r2n[i], r2n[i + 1], "r", "l", color=GREEN, width=1.4)
    arrow(s, r1n[3]["b"], r2n[0]["t"], color=GREEN, width=1.4)

    # 三大约束在案例中的体现
    tags = [("文档去黑话 → 用户故事+流程图", PURPLE),
            ("流程合规 → 编码规范规则约束生成", BLUE),
            ("架构防腐 → 方案评审给选型对比", TEAL)]
    for i, (t, c) in enumerate(tags):
        cx = 5.7 + i * 2.42
        chip = rect(s, cx, 4.85, 2.3, 1.05, WHITE, c, 1.25, rounded=True, radius=0.08)
        set_text(chip, t, 10, INK, True, line_spacing=1.05)

    evidence(s, [
        ("真实案例：一个“安装时自动配置代码检查工具”的小需求，跑完整流水线 → 四件套交付；需求文档里是业务流程图（安装→扫描→发现依赖→配置→安装→验证），不是函数指针说明。", 10, INK),
    ])


def p7(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P7", "产业拓展落地场景（0→1 与存量）",
           "可复制 + 存量兼容，不止 Demo——三个案例累计 22 人月 / 13k+ 行，覆盖绿地 / 棕地 / 演进三形态。")

    # 量化徽标
    kpi = rect(s, 10.0, 1.45, 2.85, 0.95, S_ORANGE[0], None, rounded=True, radius=0.1)
    set_text(kpi, "22 人月 / 13k+ 行\n绿地·棕地·演进", 13, WHITE, True, line_spacing=1.05)

    # 绿地泳道
    rect(s, 0.5, 1.5, 9.3, 1.95, TEAL_BG, TEAL, 1.4, rounded=True, radius=0.04)
    set_text(rect(s, 0.5, 1.5, 2.1, 0.55, TEAL, None, rounded=True, radius=0.1),
             "绿地 0→1", 12, WHITE, True)
    textbox(s, 2.7, 1.5, 7.0, 0.55, [("工具箱：8 人月 / 6k 行 —— 直接依赖改为依赖新增中间层", 11, INK, True)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    g = ["需求", "GC-SOP\n全流程", "四件套\n需求/设计/测试/拆解", "编码+扫描修复", "无前期腐化"]
    gn = []
    for i, t in enumerate(g):
        pal = P_CARD if i == 0 else (S_TEAL if i == len(g) - 1 else P_TEAL)
        gn.append(node(s, 0.7 + i * 1.82, 2.55, 1.7, 0.75, t, pal, 9.5, True))
    for i in range(len(gn) - 1):
        connect(s, gn[i], gn[i + 1], "r", "l", color=TEAL, width=1.4)

    # 棕地泳道
    rect(s, 0.5, 3.6, 12.33, 1.95, ORANGE_BG, ORANGE, 1.4, rounded=True, radius=0.04)
    set_text(rect(s, 0.5, 3.6, 2.1, 0.55, ORANGE, None, rounded=True, radius=0.1),
             "棕地重生", 12, WHITE, True)
    textbox(s, 2.7, 3.6, 10.0, 0.55,
            [("意图路由：11 人月 / 4.3k 行（参考两款旧芯片，适配新芯片+重构底层）　|　记录回放：3 人月（日志+执行重放，复现概率性问题）",
              10.5, INK, True)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    br = ["代码现状分析\n读懂旧芯片代码", "腐化体检报告", "重构路径设计", "适配新芯片\n替换底层依赖"]
    bn = []
    for i, t in enumerate(br):
        bn.append(node(s, 0.7 + i * 3.05, 4.6, 2.85, 0.78, t, P_ORANGE, 10, True))
    for i in range(len(bn) - 1):
        connect(s, bn[i], bn[i + 1], "r", "l", color=ORANGE, width=1.4)

    evidence(s, [
        ("产物侧双层背书：端侧框架“通道模块”本身就是棕地重构实证——重构前列了 7 条架构腐化（如：上下层双向循环依赖；927 行类混 8 职责；编译不可裁剪…）；", 10, INK),
        ("重构后：通道升为顶层模块、接口切断循环依赖、字符串路由替代枚举、构建期可裁剪。方法（现状分析巡检）+ 产物（真改过）都有，不是 Demo。", 10, INK),
    ])


def p8(prs):
    s = new_slide(prs)
    slide_bg(s)
    header(s, "P8", "范式转移与效能全景展望",
           "AI 吞掉“从需求到代码”的中间执行层，架构师须向上生长（业务本质）、向下扎根（系统不变量）。")

    # 角色跃迁
    rect(s, 0.5, 1.5, 4.0, 0.5, NAVY, None, rounded=True, radius=0.1)
    set_text(rect(s, 0.5, 1.5, 4.0, 0.5, NAVY, None, rounded=True, radius=0.1),
             "架构师角色跃迁", 12.5, WHITE, True)
    r1 = node(s, 0.55, 2.15, 3.9, 1.15,
              "过去 · 顶级码农+指挥官\n靠技术深度｜管确定性资源\n日常啃代码评审", P_GRAY, 10.5)
    r2 = node(s, 0.55, 3.45, 3.9, 1.15,
              "现在 · 规则立法者+系统经济学家\n靠业务抽象力｜管不确定性风险\n审问 AI + 混沌验证", P_BLUE, 10.5, True)
    arrow(s, r1["b"], r2["t"], color=BLUE, width=1.8)

    # 三角博弈 KPI
    rect(s, 4.7, 1.5, 4.0, 0.5, ORANGE, None, rounded=True, radius=0.1)
    set_text(rect(s, 4.7, 1.5, 4.0, 0.5, ORANGE, None, rounded=True, radius=0.1),
             "成本 / 速度 / 质量 三角博弈", 12, WHITE, True)
    k = [
        ("速度", "✅ 22 人月 / 13k+ 行　⬜ 冷启动 ___×", GREEN),
        ("质量", "✅ 生成前穷举+逐行验证 · 覆盖率基线 60%+　⬜ 覆盖率 __→__%", BLUE),
        ("成本", "✅ 增量扫描(仅变更)+闭环修复　⬜ 维护 -__% / 回归 ___", ORANGE),
    ]
    for i, (h, body, c) in enumerate(k):
        yy = 2.15 + i * 0.83
        rect(s, 4.75, yy, 0.95, 0.72, c, None, rounded=True, radius=0.15)
        set_text(rect(s, 4.75, yy, 0.95, 0.72, c, None, rounded=True, radius=0.15),
                 h, 12, WHITE, True)
        card = rect(s, 5.78, yy, 2.85, 0.72, WHITE, LINE, 1.1, rounded=True, radius=0.08)
        set_text(card, body, 9, INK, False, PP_ALIGN.LEFT, line_spacing=1.05, mleft=0.1)

    # 同源闭环
    rect(s, 8.85, 1.5, 4.0, 0.5, TEAL, None, rounded=True, radius=0.1)
    set_text(rect(s, 8.85, 1.5, 4.0, 0.5, TEAL, None, rounded=True, radius=0.1),
             "方法与载体同源", 12.5, WHITE, True)
    a_line = node(s, 8.9, 2.35, 3.9, 0.95, "A 线 · 端侧框架\n（编码规范）", P_TEAL, 12, True)
    b_line = node(s, 8.9, 3.55, 3.9, 0.95, "B 线 · GC-SOP\n（同一套编码规范）", P_ORANGE, 12, True)
    arrow(s, a_line["b"], b_line["t"], color=GRAY, width=1.8, dashed=True, tail=True)
    textbox(s, 8.9, 4.55, 3.9, 0.4, [("通道模块重构＝现状分析巡检，方法与产物互证", 9.5, GRAY, True)],
            align=PP_ALIGN.CENTER)

    # 收尾金句 banner
    K = rect(s, 0.5, 5.35, 12.33, 0.85, NAVY, None, rounded=True, radius=0.06)
    set_text(K, "向上生长（业务本质）· 向下扎根（系统不变量）· 设计完成即交付", 16, WHITE, True)

    evidence(s, [
        ("终极归结：变的是生存技能（技术操控力 → 抽象建模与 AI 编排力）；不变的是使命——在成本/速度/质量三角中，做最“不坏”的权衡。", 10.5, INK),
    ], y=6.32, h=0.82)


def closing(prs):
    s = new_slide(prs)
    rect(s, -0.06, -0.06, SW + 0.12, SH + 0.12, NAVY, None, rounded=False)
    rect(s, 0, 3.05, SW, 0.03, ORANGE, None, rounded=False)
    textbox(s, 1.0, 2.15, 11.3, 0.9,
            [("用确定性流程约束不确定性生成", 34, WHITE, True)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, 1.0, 3.35, 11.3, 0.8,
            [("向上生长，向下扎根。", 22, ORANGE, True)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, 1.0, 4.6, 11.3, 0.6,
            [("A 线（端侧运行基座）× B 线（GC-SOP 方法）——方法与载体同源，互为佐证。", 14, INK_ON)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    textbox(s, 1.0, 6.4, 11.3, 0.5, [("谢谢观看", 16, GRAY_L)],
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def build():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    cover(prs)
    agenda(prs)
    p1(prs)
    p2(prs)
    p3(prs)
    p4(prs)
    p5(prs)
    p6(prs)
    p7(prs)
    p8(prs)
    closing(prs)
    prs.save(OUT)
    print(f"已生成: {OUT}  （共 {len(prs.slides)} 页）")


if __name__ == "__main__":
    build()
