# -*- coding: utf-8 -*-
"""
溯源之路：触发 GC-SOP 的故事 —— 汇报 PPT 生成器

叙事主线（六个演进阶段）：
    每一次“当时的做法（痛点）” → “暴露出什么问题” → “倒逼出什么能力/交付物”，
    六件交付物层层累积，最终串联成 GC-SOP。

样式规范（严格遵循需求）：
    * 背景：纯白
    * 字体：微软雅黑
    * 大标题：#C00000，24pt，加粗，左对齐（页面最上方）
    * 副标题：#000000，14pt，背景框 #F2F2F2（描述总结/结论信息）
    * 正文：#000000，10~12pt
    * 正文强调：#0000FF
    * 排版：最上=大标题(左对齐)，其下=副标题(结论)，主体=正文/图标/示意图/架构图

运行:  python3 build_journey_ppt.py
输出:  GC-SOP溯源之路.pptx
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
OUT = ROOT / "GC-SOP溯源之路.pptx"
OUT_ONE = ROOT / "GC-SOP溯源之路-一页版.pptx"

SW, SH = 13.333, 7.5
FONT = "微软雅黑"

# ------- 调色板（遵循样式规范）-------
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
RED     = RGBColor(0xC0, 0x00, 0x00)   # 大标题 / 强调结构色
BLACK   = RGBColor(0x00, 0x00, 0x00)   # 副标题 / 正文
GRAY_BG = RGBColor(0xF2, 0xF2, 0xF2)   # 副标题背景框 / 中性卡片
BLUE    = RGBColor(0x00, 0x00, 0xFF)   # 正文强调
LINE    = RGBColor(0xBF, 0xBF, 0xBF)   # 边框
GRAY_TX = RGBColor(0x59, 0x59, 0x59)   # 弱文字
RED_BG  = RGBColor(0xFB, 0xE8, 0xE8)   # 浅红（问题卡）
RED_DK  = RGBColor(0x9C, 0x00, 0x00)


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


def rect(slide, x, y, w, h, fill=None, line=None, line_w=1.25,
         rounded=True, radius=0.08, mso=None, dash=None):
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
            ln.append(ln.makeelement(qn("a:prstDash"), {"val": dash}))
    sp.shadow.inherit = False
    if mso == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp


def set_text(shape, lines, size=11, color=BLACK, bold=False,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
             line_spacing=1.05, mleft=0.08, mtop=0.04):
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
        p.space_after = Pt(2)
        if isinstance(ln, (tuple, list)) and ln and isinstance(ln[0], (tuple, list)):
            # 段内多 run: [(text,size,color,bold), ...]
            for r in ln:
                run = p.add_run()
                _set_run(run, r[0], r[1] if len(r) > 1 else size,
                         r[2] if len(r) > 2 else color, r[3] if len(r) > 3 else bold)
        elif isinstance(ln, (tuple, list)):
            run = p.add_run()
            _set_run(run, ln[0], ln[1] if len(ln) > 1 and ln[1] else size,
                     ln[2] if len(ln) > 2 and ln[2] else color,
                     ln[3] if len(ln) > 3 else bold)
        else:
            run = p.add_run()
            _set_run(run, ln, size, color, bold)
    return shape


def anchors(x, y, w, h):
    return {"x": x, "y": y, "w": w, "h": h, "cx": x + w / 2, "cy": y + h / 2,
            "l": (x, y + h / 2), "r": (x + w, y + h / 2),
            "t": (x + w / 2, y), "b": (x + w / 2, y + h)}


def node(slide, x, y, w, h, text, fill=GRAY_BG, line=LINE, tcolor=BLACK,
         size=11, bold=False, rounded=True, radius=0.1, align=PP_ALIGN.CENTER,
         line_w=1.25, line_spacing=1.05, anchor=MSO_ANCHOR.MIDDLE):
    sp = rect(slide, x, y, w, h, fill, line, line_w, rounded, radius)
    set_text(sp, text, size, tcolor, bold, align, anchor, line_spacing)
    d = anchors(x, y, w, h)
    d["sp"] = sp
    return d


def arrow(slide, p1, p2, color=RED, width=2.0, dashed=False, head=True, tail=False):
    cxn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                     Inches(p1[0]), Inches(p1[1]),
                                     Inches(p2[0]), Inches(p2[1]))
    cxn.line.color.rgb = color
    cxn.line.width = Pt(width)
    ln = cxn.line._get_or_add_ln()
    if dashed:
        ln.append(ln.makeelement(qn("a:prstDash"), {"val": "dash"}))
    if tail:
        ln.append(ln.makeelement(qn("a:headEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    if head:
        ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    cxn.shadow.inherit = False
    return cxn


def connect(slide, a, b, sa="r", sb="l", color=RED, width=2.0, dashed=False):
    arrow(slide, a[sa], b[sb], color, width, dashed)


def textbox(slide, x, y, w, h, lines, size=11, color=BLACK, bold=False,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.1):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text(tb, lines, size, color, bold, align, anchor, line_spacing,
             mleft=0.02, mtop=0.02)
    return tb


def bg(slide):
    rect(slide, -0.1, -0.1, SW + 0.2, SH + 0.2, WHITE, None, rounded=False)


def title_block(slide, title, subtitle):
    """页面顶部：大标题(左对齐,红,24pt,加粗) + 副标题(结论,14pt,F2F2F2 背景框)。"""
    textbox(slide, 0.5, 0.32, 12.3, 0.72, [(title, 24, RED, True)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    rect(slide, 0.5, 1.06, 12.33, 0.032, RED, None, rounded=False)  # 红色分隔线
    sub = rect(slide, 0.5, 1.2, 12.33, 0.72, GRAY_BG, None, rounded=True, radius=0.05)
    set_text(sub, subtitle, 14, BLACK, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE,
             line_spacing=1.08, mleft=0.18)


STAGES = [
    {
        "no": "阶段一", "name": "野蛮生长",
        "sub": [(("起点是纯手工澄清与设计 + Vibe Coding；AI 只顾局部实现、偏离顶层目标 —— ", 14, BLACK),
                 ("第一课：必须给 AI 加“过程约束”。", 14, BLACK, True))],
        "do": ["人澄清需求 + 人设计方案", "+ Vibe Coding（放手让 AI 写）"],
        "prob": ["AI 偷懒、目标偏离", "只关注局部代码实现，忘记系统顶层目标", "产出“能用但不对”的废代码"],
        "deliv": [(("需要「过程约束」", 13, BLUE, True),), (("不能任由 AI 自由发挥", 11, BLACK),)],
    },
    {
        "no": "阶段二", "name": "盲目引入开源范式",
        "sub": [(("直接套用 OpenSpec 反而设计不足、文档沦为“代码堆砌” —— ", 14, BLACK),
                 ("需要贴合嵌入式场景的设计规范。", 14, BLACK, True))],
        "do": ["强行套用 OpenSpec 规范", "（照搬业界开源范式）"],
        "prob": ["设计考虑不充分", "子模块分解过于简单，缺 L3/L4 级详细设计", "设计文档变“代码堆砌”，无法指导开发"],
        "deliv": [(("贴合嵌入式场景的软件设计规范", 12.5, BLUE, True),),
                  (("关注接口契约与生命周期", 11, BLACK),)],
    },
    {
        "no": "阶段三", "name": "自研设计规范（应对 C++ 复杂性）",
        "sub": [(("自研 Spec + TDD 解决了流程面，但 C++ 落地细节仍层出不穷 —— ", 14, BLACK),
                 ("需沉淀可复用的“工具箱”。", 14, BLACK, True))],
        "do": ["自定义 软件设计 Spec", "+ TDD（测试驱动开发）"],
        "prob": ["流程面已解决，但落地 C++ 时问题依旧", "接口隔离、内存生命周期、RAII 层出不穷", "缺乏通用解法"],
        "deliv": [(("交付「工具箱」", 13, BLUE, True),),
                  (("可复用 C++ 代码模板 + 设计模式库", 11, BLACK),)],
    },
    {
        "no": "阶段四", "name": "前置澄清（应对模糊需求）",
        "sub": [(("设计有了，但需求源头模糊、返工严重 —— ", 14, BLACK),
                 ("用“快慢思考”把模糊点消灭在设计之前。", 14, BLACK, True))],
        "do": ["自定义 澄清需求 Skill", "（把澄清能力单点化）"],
        "prob": ["需求源头模糊", "子系统(感知/规划)依赖、异构硬件适配依赖没理清", "模糊点拖到编码阶段才暴露，返工严重"],
        "deliv": [(("交付「快慢思考」", 13, BLUE, True),),
                  (("强制 AI 深度推演，", 11, BLACK), ("将模糊点消灭在设计之前", 11, BLACK, True))],
    },
    {
        "no": "阶段五", "name": "串联成链（单点变体系）",
        "sub": [(("单点 Skill 好用却难推广 —— ", 14, BLACK),
                 ("打通完整工作流，并让每步决策可追溯。", 14, BLACK, True))],
        "do": ["尝试 系列化 SOP", "（把单点 Skill 串起来）"],
        "prob": ["单点 Skill 虽好，但推广极难", "缺一键启动引导，开发者不会按顺序点",
                 "需打通 头脑风暴→澄清→设计→开发"],
        "deliv": [(("交付「Harness 工作流」", 12.5, BLUE, True),),
                  (("+ 大模型回放与垂域查询", 11, BLUE, True),),
                  (("可追溯每一步决策依据", 11, BLACK),)],
    },
    {
        "no": "阶段六", "name": "质量闭环（测试左移）",
        "sub": [(("开发完但测试与设计脱节、覆盖不全 —— ", 14, BLACK),
                 ("让测试消费澄清与设计文档，自动生成用例与报告。", 14, BLACK, True))],
        "do": ["开发 系统测试 Skill", "（在开发完成后补测试）"],
        "prob": ["测试用例和架构设计文档脱节", "测试覆盖不全"],
        "deliv": [(("消费澄清与设计文档", 12.5, BLUE, True),),
                  (("自动生成符合覆盖率要求的", 11, BLACK), ("测试用例 + 测试报告", 11, BLACK, True))],
    },
]

# 概览用短名与交付物关键词
OVERVIEW = [
    ("野蛮生长", "过程约束"),
    ("开源范式", "嵌入式设计规范"),
    ("设计规范", "C++ 工具箱"),
    ("前置澄清", "快慢思考"),
    ("串联成链", "Harness 工作流+回放"),
    ("质量闭环", "系统测试自动生成"),
]


def stepper(slide, current, y=6.55):
    """底部进度条：六个阶段，当前高亮。"""
    n = len(OVERVIEW)
    w, gap = 1.9, 0.18
    total = n * w + (n - 1) * gap
    x0 = (SW - total) / 2
    for i, (nm, _) in enumerate(OVERVIEW):
        cx = x0 + i * (w + gap)
        on = (i == current)
        rect(slide, cx, y, w, 0.5,
             RED if on else GRAY_BG, RED if on else LINE, 1.1,
             rounded=True, radius=0.35)
        set_text(rect(slide, cx, y, w, 0.5, RED if on else GRAY_BG,
                      RED if on else LINE, 1.1, rounded=True, radius=0.35),
                 f"{i+1}·{nm}", 9.5, WHITE if on else GRAY_TX, on)
        if i < n - 1:
            arrow(slide, (cx + w, y + 0.25), (cx + w + gap, y + 0.25),
                  color=LINE, width=1.2)


# ===========================================================================
# 幻灯片
# ===========================================================================
def new_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def cover(prs):
    s = new_slide(prs)
    bg(s)
    rect(s, 0.5, 2.35, 0.16, 1.75, RED, None, rounded=False)
    textbox(s, 0.85, 2.35, 11.6, 1.15, [(("溯源之路：", 40, RED, True),
                                         ("触发 GC-SOP 的故事", 40, RED, True))],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    sub = rect(s, 0.85, 3.75, 11.4, 0.9, GRAY_BG, None, rounded=True, radius=0.06)
    set_text(sub, [(("从野蛮生长到质量闭环——", 15, BLACK),
                    ("每一步痛点，倒逼出一件交付物，最终串成 GC-SOP。", 15, BLACK, True))],
             14, BLACK, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, mleft=0.2)
    # 六阶段一行小览
    textbox(s, 0.85, 5.05, 11.5, 0.4,
            [(("主线：", 12, BLACK, True),
              ("做法(痛点) → 暴露的问题 → 倒逼出的能力 / 交付物", 12, BLUE, True))],
            align=PP_ALIGN.LEFT)
    names = "  ➜  ".join([f"{i+1} {nm}" for i, (nm, _) in enumerate(OVERVIEW)])
    textbox(s, 0.85, 5.5, 11.6, 0.5, [(names, 12, GRAY_TX, False)], align=PP_ALIGN.LEFT)
    textbox(s, 0.85, 6.7, 11.0, 0.4,
            [("背景：AI 工程化研发 · 家庭端侧 Agent 框架", 11, GRAY_TX)], align=PP_ALIGN.LEFT)


def overview(prs):
    s = new_slide(prs)
    bg(s)
    title_block(s, "溯源全景：六个阶段，六件交付物",
                [(("每一次痛点都倒逼出一件可复用能力，", 14, BLACK),
                  ("层层累积、串联成 GC-SOP。", 14, BLACK, True))])
    n = 6
    w, gap = 1.92, 0.13
    x0 = 0.5
    top_y, dev_y = 2.35, 4.15
    tops, devs = [], []
    for i, (nm, dv) in enumerate(OVERVIEW):
        cx = x0 + i * (w + gap)
        tp = node(s, cx, top_y, w, 1.35,
                  [(("%d · %s" % (i + 1, nm)), 11.5, WHITE, True)],
                  fill=RED, line=RED, tcolor=WHITE, radius=0.1)
        # 阶段编号圆点
        tops.append(tp)
        dv_box = node(s, cx, dev_y, w, 1.25,
                      [(("交付物", 9.5, GRAY_TX, True),), ((dv, 11, BLUE, True),)],
                      fill=GRAY_BG, line=LINE, radius=0.1, line_spacing=1.1)
        devs.append(dv_box)
        arrow(s, tp["b"], dv_box["t"], color=RED, width=1.6)
    for i in range(n - 1):
        arrow(s, tops[i]["r"], tops[i + 1]["l"], color=RED, width=1.6)
    # 收敛横幅
    banner = rect(s, 0.5, 5.7, 12.33, 0.7, RED, None, rounded=True, radius=0.1)
    set_text(banner, [(("六件交付物累积 = ", 15, WHITE, True),
                       ("GC-SOP（研发作业全流程增强套件）", 15, WHITE, True))],
             15, WHITE, True)
    textbox(s, 0.5, 6.55, 12.3, 0.5,
            [(("阅读方式：", 11, BLACK, True),
              ("上排=阶段(做法/痛点)，下排=该阶段倒逼出的交付物；从左到右即“溯源之路”。", 11, BLACK))],
            align=PP_ALIGN.LEFT)


def stage_page(prs, idx):
    st = STAGES[idx]
    s = new_slide(prs)
    bg(s)
    title_block(s, f"{st['no']} · {st['name']}", st["sub"])

    labels = [("当时的做法（痛点）", GRAY_TX, GRAY_BG, LINE),
              ("暴露出什么问题？", RED, RED_BG, RED),
              ("倒逼出的能力 / 交付物", RED, WHITE, RED)]
    bodies = [st["do"], st["prob"], st["deliv"]]
    cw, gap = 3.72, 0.585
    y0, ch = 2.4, 3.35
    cards = []
    for i in range(3):
        cx = 0.5 + i * (cw + gap)
        lbl, lcol, fill, bord = labels[i]
        thick = 2.0 if i == 2 else 1.3
        card = rect(s, cx, y0, cw, ch, fill, bord, thick, rounded=True, radius=0.045)
        # 头部标签带
        hb = rect(s, cx, y0, cw, 0.6, bord if i else RGBColor(0xD9, 0xD9, 0xD9),
                  None, rounded=True, radius=0.1)
        set_text(hb, lbl, 12.5, WHITE if i else BLACK, True)
        # 正文
        if i < 2:
            items = [(("• " + t), 11.5, BLACK, (i == 1 and t == bodies[i][0])) for t in bodies[i]]
            textbox(s, cx + 0.22, y0 + 0.78, cw - 0.42, ch - 0.95, items,
                    align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.28)
        else:
            # 交付物：蓝色强调
            set_text(rect(s, cx + 0.2, y0 + 0.8, cw - 0.4, ch - 1.0, WHITE, None,
                          rounded=False),
                     st["deliv"], 12, BLACK, False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP,
                     line_spacing=1.4, mleft=0.05)
        cards.append(anchors(cx, y0, cw, ch))
    # 卡片间红色箭头（问题倒逼）
    arrow(s, cards[0]["r"], cards[1]["l"], color=RED, width=2.4)
    arrow(s, cards[1]["r"], cards[2]["l"], color=RED, width=2.4)
    textbox(s, cards[0]["r"][0] - 0.05, y0 + ch / 2 - 0.55, gap + 0.1, 0.4,
            [("暴露", 9, GRAY_TX)], align=PP_ALIGN.CENTER)
    textbox(s, cards[1]["r"][0] - 0.05, y0 + ch / 2 - 0.55, gap + 0.1, 0.4,
            [("倒逼", 9, RED, True)], align=PP_ALIGN.CENTER)

    stepper(s, idx)


def summary(prs):
    s = new_slide(prs)
    bg(s)
    title_block(s, "溯源归结：六件交付物 → GC-SOP",
                [(("痛点驱动、逐层沉淀：过程约束 → 设计规范 → 工具箱 → 快慢思考 → 工作流 → 测试闭环，", 14, BLACK),
                  ("最终合成 GC-SOP。", 14, BLACK, True))])
    # 左：六件交付物纵向堆叠
    items = ["① 过程约束", "② 嵌入式设计规范", "③ C++ 工具箱",
             "④ 快慢思考（深度推演）", "⑤ Harness 工作流 + 回放", "⑥ 系统测试自动生成"]
    y = 2.12
    boxes = []
    for i, t in enumerate(items):
        b = node(s, 0.6, y, 5.4, 0.56, [(t, 12, BLUE, True)],
                 fill=GRAY_BG, line=LINE, align=PP_ALIGN.LEFT, radius=0.12)
        boxes.append(b)
        y += 0.63
    # 右：GC-SOP 汇聚
    gc = rect(s, 8.3, 2.7, 4.4, 2.3, RED, None, rounded=True, radius=0.06)
    set_text(gc, [(("GC-SOP", 30, WHITE, True),),
                  (("研发作业全流程增强套件", 13, WHITE, True),),
                  (("设计完成即交付", 12, WHITE, False),)],
             align=PP_ALIGN.CENTER, line_spacing=1.25)
    # 汇聚箭头
    for b in boxes:
        arrow(s, b["r"], (8.3, 3.85), color=RED, width=1.4)
    # 底部结论条
    band = rect(s, 0.5, 6.15, 12.33, 0.62, GRAY_BG, LINE, 1.1, rounded=True, radius=0.08)
    set_text(band, [(("一句话：", 12.5, BLACK, True),
                     ("GC-SOP 不是一次设计出来的，而是被真实痛点“一步步倒逼”沉淀出来的确定性流程。",
                      12.5, BLUE, True))],
             12.5, BLACK, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, mleft=0.2)


def set_cell(cell, lines, size=10, color=BLACK, bold=False, fill=WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.02):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = anchor
    cell.margin_left = Inches(0.09)
    cell.margin_right = Inches(0.07)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame
    tf.word_wrap = True
    if isinstance(lines, str):
        lines = [lines]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(1)
        if isinstance(ln, (list, tuple)) and ln and isinstance(ln[0], (list, tuple)):
            for r in ln:
                run = p.add_run()
                _set_run(run, r[0], r[1] if len(r) > 1 else size,
                         r[2] if len(r) > 2 else color, r[3] if len(r) > 3 else bold)
        else:
            run = p.add_run()
            _set_run(run, ln if isinstance(ln, str) else ln[0], size, color, bold)


# 一页版内容（六阶段 × 四列，精简至单页）
ONEPAGE_ROWS = [
    ("阶段一 · 野蛮生长",
     "人澄清需求 + 人设计方案 + Vibe Coding",
     "AI 偷懒、目标偏离：只顾局部实现、忘记系统顶层目标，产出“能用但不对”的废代码",
     [(("需要「过程约束」", 10.5, BLUE, True),), (("不能任由 AI 自由发挥", 10, BLACK),)]),
    ("阶段二 · 盲目引入开源范式",
     "强行套用 OpenSpec 规范",
     "设计考虑不充分：子模块分解过简、缺 L3/L4 详细设计，文档沦为“代码堆砌”，无法指导开发",
     [(("贴合嵌入式场景的软件设计规范", 10.5, BLUE, True),), (("关注接口契约与生命周期", 10, BLACK),)]),
    ("阶段三 · 自研设计规范（应对 C++ 复杂性）",
     "自定义 软件设计 Spec + TDD",
     "流程面已解决，但落地 C++ 时：接口隔离、内存生命周期、RAII 层出不穷，缺乏通用解法",
     [(("交付「工具箱」", 10.5, BLUE, True),), (("可复用 C++ 代码模板 + 设计模式库", 10, BLACK),)]),
    ("阶段四 · 前置澄清（应对模糊需求）",
     "自定义 澄清需求 Skill",
     "需求源头模糊：子系统依赖 / 异构硬件适配没理清，模糊点拖到编码才暴露，返工严重",
     [(("交付「快慢思考」", 10.5, BLUE, True),), (("强制深度推演，模糊点消灭在设计前", 10, BLACK),)]),
    ("阶段五 · 串联成链（单点变体系）",
     "尝试 系列化 SOP",
     "单点 Skill 好但推广极难：缺一键启动引导，需打通 头脑风暴→澄清→设计→开发 全流程",
     [(("交付「Harness 工作流」+ 回放", 10.5, BLUE, True),), (("大模型回放与垂域查询，决策可追溯", 10, BLACK),)]),
    ("阶段六 · 质量闭环（测试左移）",
     "开发 系统测试 Skill",
     "测试用例与架构设计文档脱节，测试覆盖不全",
     [(("消费澄清 + 设计文档", 10.5, BLUE, True),), (("自动生成达标测试用例 + 测试报告", 10, BLACK),)]),
]


def one_pager(prs):
    s = new_slide(prs)
    bg(s)
    title_block(s, "溯源之路：触发 GC-SOP 的故事（一页总览）",
                [(("六个演进阶段，每一次痛点倒逼出一件交付物 —— ", 14, BLACK),
                  ("做法(痛点) → 暴露的问题 → 倒逼出的能力/交付物，累积成 GC-SOP。", 14, BLACK, True))])

    heads = ["演进阶段", "当时的做法（痛点）", "暴露出什么问题？", "倒逼出的能力 / 交付物"]
    col_w = [2.35, 2.95, 4.0, 3.03]
    rows = len(ONEPAGE_ROWS) + 1
    tbl_x, tbl_y, tbl_w, tbl_h = 0.5, 2.02, sum(col_w), 4.35
    gtbl = s.shapes.add_table(rows, 4, Inches(tbl_x), Inches(tbl_y),
                              Inches(tbl_w), Inches(tbl_h)).table
    gtbl.first_row = False
    gtbl.horz_banding = False
    for j, w in enumerate(col_w):
        gtbl.columns[j].width = Inches(w)
    gtbl.rows[0].height = Inches(0.45)
    for r in range(1, rows):
        gtbl.rows[r].height = Inches(0.65)

    for j, h in enumerate(heads):
        set_cell(gtbl.cell(0, j), h, 11.5, WHITE, True, RED, PP_ALIGN.CENTER)
    for r, row in enumerate(ONEPAGE_ROWS, start=1):
        stage, do, prob, deliv = row
        band = GRAY_BG if r % 2 else WHITE
        set_cell(gtbl.cell(r, 0), [(stage, 10.5, RED_DK, True)], fill=RED_BG,
                 align=PP_ALIGN.LEFT)
        set_cell(gtbl.cell(r, 1), do, 10, BLACK, False, band, PP_ALIGN.LEFT)
        set_cell(gtbl.cell(r, 2), prob, 9.7, BLACK, False, band, PP_ALIGN.LEFT)
        set_cell(gtbl.cell(r, 3), deliv, 10, BLACK, False,
                 RGBColor(0xEC, 0xEF, 0xFC), PP_ALIGN.LEFT)

    banner = rect(s, 0.5, 6.55, sum(col_w), 0.6, RED, None, rounded=True, radius=0.1)
    set_text(banner, [(("六件交付物累积 = ", 14, WHITE, True),
                       ("GC-SOP（研发作业全流程增强套件·设计完成即交付）", 14, WHITE, True))],
             14, WHITE, True)


def build():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    cover(prs)
    overview(prs)
    for i in range(len(STAGES)):
        stage_page(prs, i)
    summary(prs)
    prs.save(OUT)
    print(f"已生成: {OUT}  （共 {len(prs.slides)} 页）")

    prs2 = Presentation()
    prs2.slide_width = Inches(SW)
    prs2.slide_height = Inches(SH)
    one_pager(prs2)
    prs2.save(OUT_ONE)
    print(f"已生成: {OUT_ONE}  （共 {len(prs2.slides)} 页）")


if __name__ == "__main__":
    build()
