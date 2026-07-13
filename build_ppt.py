from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


OUT = Path(__file__).with_name("Agent架构从洞察到工程化落地.pptx")

W, H = 13.333, 7.5
NAVY = "081426"
NAVY_2 = "0D2038"
PANEL = "102943"
PANEL_2 = "143652"
TEAL = "22D3C5"
TEAL_D = "0B827D"
BLUE = "4E8CFF"
ORANGE = "FF9D45"
RED = "FF626D"
GREEN = "55D68B"
WHITE = "F7FAFC"
TEXT = "DCE8F5"
MUTED = "8EA6BC"
LINE = "274866"
PALE = "D7E7F4"
FONT = "Microsoft YaHei"


def rgb(hex_color):
    return RGBColor.from_string(hex_color)


def add_rect(slide, x, y, w, h, fill=PANEL, line=None, radius=True, transparency=0):
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.fill.transparency = transparency
    if line:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, x, y, w, h, size=16, color=TEXT, bold=False,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, font=FONT,
             margin=0.04, line_spacing=1.05):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.runs[0]
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    return box


def add_rich_text(slide, runs, x, y, w, h, size=16, align=PP_ALIGN.LEFT,
                  valign=MSO_ANCHOR.TOP, margin=0.04):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    for text, color, bold in runs:
        r = p.add_run()
        r.text = text
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)
    return box


def add_bullets(slide, items, x, y, w, h, size=14, color=TEXT, bullet_color=TEAL,
                spacing=7, level_indent=0.18):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for idx, item in enumerate(items):
        if isinstance(item, tuple):
            title, body = item
        else:
            title, body = "", item
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(spacing)
        p.line_spacing = 1.08
        p.level = 0
        p.text = ""
        b = p.add_run()
        b.text = "●  "
        b.font.name = FONT
        b.font.size = Pt(max(8, size - 3))
        b.font.color.rgb = rgb(bullet_color)
        if title:
            r = p.add_run()
            r.text = title
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.bold = True
            r.font.color.rgb = rgb(WHITE)
        r = p.add_run()
        r.text = body
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.color.rgb = rgb(color)
    return box


def add_line(slide, x1, y1, x2, y2, color=LINE, width=1.5, dash=False):
    line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    line.line.color.rgb = rgb(color)
    line.line.width = Pt(width)
    if dash:
        line.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return line


def add_circle(slide, x, y, d, fill=TEAL, text="", text_color=NAVY, size=14):
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.fill.background()
    if text:
        add_text(slide, text, x, y, d, d, size=size, color=text_color, bold=True,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    return shape


def add_chevron(slide, x, y, w, h, fill=TEAL):
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.CHEVRON, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.fill.background()
    return shape


def add_header(slide, chapter, title, subtitle, page):
    add_text(slide, chapter.upper(), 0.55, 0.28, 2.6, 0.26, 8.5, TEAL, True)
    add_text(slide, title, 0.55, 0.62, 11.9, 0.48, 25, WHITE, True)
    add_text(slide, subtitle, 0.57, 1.15, 11.8, 0.31, 10.5, MUTED)
    add_line(slide, 0.55, 1.55, 12.78, 1.55, LINE, 1)
    add_text(slide, f"{page:02d}", 12.35, 0.31, 0.42, 0.25, 9, MUTED, True,
             PP_ALIGN.RIGHT)


def add_footer(slide, source=None, template=False):
    if source:
        add_text(slide, source, 0.57, 7.15, 11.9, 0.18, 6.5, MUTED)
    if template:
        add_rect(slide, 11.55, 7.06, 1.22, 0.24, TEAL_D, radius=True)
        add_text(slide, "可编辑模板", 11.58, 7.075, 1.16, 0.16, 7, WHITE, True,
                 PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, margin=0)


def base_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb(NAVY)
    add_rect(slide, 10.75, -0.65, 3.25, 2.25, TEAL_D, radius=False, transparency=74)
    add_rect(slide, -0.65, 6.55, 3.4, 1.65, BLUE, radius=False, transparency=88)
    return slide


def slide1(prs):
    s = base_slide(prs)
    add_text(s, "AGENT ENGINEERING · 2026", 0.6, 0.36, 3.6, 0.28, 9, TEAL, True)
    add_text(s, "Agent架构\n从洞察到工程化落地", 0.6, 0.86, 7.0, 1.25, 29, WHITE, True)
    add_rich_text(s, [("核心命题｜", MUTED, False), ("用确定性流程，约束不确定性生成", ORANGE, True)],
                  0.63, 2.25, 6.8, 0.35, 14)

    # Opportunity card
    add_rect(s, 7.75, 0.7, 4.95, 2.0, PANEL_2, line=LINE)
    add_text(s, "时代机遇", 8.05, 0.98, 1.2, 0.28, 12, TEAL, True)
    add_text(s, "38.2万+", 8.02, 1.31, 2.2, 0.55, 30, WHITE, True)
    add_text(s, "OpenClaw GitHub Stars\n2026.07 实时口径", 10.1, 1.39, 2.1, 0.55, 10, MUTED)
    add_line(s, 8.03, 2.03, 12.35, 2.03, LINE, 1)
    add_text(s, "通用Agent框架繁荣", 8.03, 2.15, 2.0, 0.27, 10, PALE, True)
    add_text(s, "≠", 10.11, 2.1, 0.42, 0.32, 18, ORANGE, True, PP_ALIGN.CENTER)
    add_text(s, "端侧产业可落地", 10.68, 2.15, 1.7, 0.27, 10, PALE, True)

    add_text(s, "家庭智能体的真实约束", 0.62, 2.98, 3.2, 0.3, 14, WHITE, True)
    constraints = [("弱算力", "CPU / RAM / ROM"), ("低延迟", "实时响应与闭环"), ("高隐私", "数据尽量不出端")]
    for i, (title, body) in enumerate(constraints):
        x = 0.62 + i * 2.26
        add_rect(s, x, 3.38, 2.02, 0.88, NAVY_2, line=LINE)
        add_circle(s, x + 0.16, 3.61, 0.35, [BLUE, TEAL, ORANGE][i], str(i + 1), NAVY, 10)
        add_text(s, title, x + 0.62, 3.5, 1.2, 0.24, 12, WHITE, True)
        add_text(s, body, x + 0.62, 3.78, 1.28, 0.20, 8, MUTED)

    add_text(s, "三大落地鸿沟", 0.62, 4.67, 2.2, 0.3, 14, WHITE, True)
    gaps = [
        ("01", "资源鸿沟", "云端大算力依赖\n难以进入嵌入式设备", BLUE),
        ("02", "闭环鸿沟", "感知—规划—执行\n无法形成实时主动服务", TEAL),
        ("03", "内容鸿沟", "文档堆代码与黑话\n无法指导团队协作", ORANGE),
    ]
    for i, (num, title, body, c) in enumerate(gaps):
        x = 0.62 + i * 4.06
        add_rect(s, x, 5.1, 3.75, 1.47, PANEL, line=LINE)
        add_text(s, num, x + 0.18, 5.29, 0.42, 0.25, 10, c, True)
        add_text(s, title, x + 0.72, 5.26, 1.8, 0.28, 14, WHITE, True)
        add_text(s, body, x + 0.18, 5.72, 3.2, 0.55, 10, PALE)
        add_rect(s, x, 6.49, 3.75, 0.08, c, radius=False)
    add_footer(s, "数据源：GitHub openclaw/openclaw（2026-07-13）；25.2万为阶段性里程碑，当前约38.2万。")


def slide2(prs):
    s = base_slide(prs)
    add_header(s, "第一章｜背景、痛点与目标", "痛点深挖：从“能生成”到“可交付”",
               "问题不在AI会不会写，而在输出能否持续满足工程契约。", 2)
    add_text(s, "内部质量的双重失控", 0.58, 1.82, 3.0, 0.3, 14, WHITE, True)
    pains = [
        ("工程质量之痛", "依赖随意引入，资源边界被击穿；代码风格与测试覆盖不符合既定流程。", RED, "依赖漂移"),
        ("设计失效之痛", "架构文档退化为代码流水账；模块边界、责任与数据契约缺失。", ORANGE, "文档失约"),
    ]
    for i, (title, body, c, tag) in enumerate(pains):
        y = 2.26 + i * 1.55
        add_rect(s, 0.58, y, 5.05, 1.28, PANEL, line=LINE)
        add_rect(s, 0.58, y, 0.08, 1.28, c, radius=False)
        add_text(s, title, 0.85, y + 0.18, 2.25, 0.28, 14, WHITE, True)
        add_rect(s, 4.36, y + 0.16, 0.95, 0.27, c, radius=True, transparency=12)
        add_text(s, tag, 4.4, y + 0.20, 0.87, 0.16, 7.5, NAVY, True, PP_ALIGN.CENTER)
        add_text(s, body, 0.85, y + 0.57, 4.35, 0.48, 10.5, PALE)
    add_rect(s, 0.58, 5.5, 5.05, 0.82, NAVY_2, line=RED)
    add_rich_text(s, [("宣战对象：", MUTED, False), ("AI输出的不可控性 × 流程不合规", RED, True)],
                  0.82, 5.75, 4.55, 0.25, 12.5)

    add_chevron(s, 5.88, 3.43, 0.58, 0.88, TEAL_D)
    add_text(s, "破局", 5.83, 4.37, 0.7, 0.25, 9, TEAL, True, PP_ALIGN.CENTER)

    add_text(s, "两阶段目标", 6.73, 1.82, 2.0, 0.3, 14, WHITE, True)
    goals = [
        ("01", "快速借鉴", "借助AI完成开源洞察", "Superpowers：流程门禁\nOpenClaw：松耦合与本地优先", BLUE),
        ("02", "可靠落地", "用GC-SOP固化产业规则", "从“能用”跨越到\n“符合产业标准、可持续交付”", TEAL),
    ]
    for i, (num, title, desc, example, c) in enumerate(goals):
        y = 2.26 + i * 1.7
        add_rect(s, 6.73, y, 5.98, 1.43, PANEL_2, line=LINE)
        add_circle(s, 6.96, y + 0.25, 0.54, c, num, NAVY, 10)
        add_text(s, title, 7.7, y + 0.19, 1.45, 0.28, 15, WHITE, True)
        add_text(s, desc, 9.18, y + 0.23, 2.95, 0.23, 10, MUTED)
        add_line(s, 7.7, y + 0.64, 12.39, y + 0.64, LINE, 1)
        add_text(s, example, 7.7, y + 0.79, 4.5, 0.44, 10, PALE)
    add_rect(s, 6.73, 5.82, 5.98, 0.5, TEAL_D)
    add_text(s, "验收标准：架构可读 · 代码合规 · 测试可证 · 端侧可运行",
             6.86, 5.95, 5.72, 0.22, 10.5, WHITE, True, PP_ALIGN.CENTER)


def slide3(prs):
    s = base_slide(prs)
    add_header(s, "第二章｜解题思路与架构定义", "核心方法论与解决方案矩阵",
               "先理解问题，再定义边界，最后把规范变成可执行门禁。", 3)
    stages = [
        ("01", "洞察先行", "外部最佳实践\n＋内部真实约束", BLUE),
        ("02", "架构定义", "子系统边界\n＋接口与数据流", ORANGE),
        ("03", "规范驱动", "Skill规则\n＋自动化验收", TEAL),
    ]
    for i, (num, title, body, c) in enumerate(stages):
        x = 0.6 + i * 4.18
        add_rect(s, x, 1.85, 3.55, 1.1, PANEL, line=c)
        add_circle(s, x + 0.2, 2.13, 0.46, c, num, NAVY, 9)
        add_text(s, title, x + 0.82, 2.01, 1.45, 0.27, 14, WHITE, True)
        add_text(s, body, x + 2.1, 2.0, 1.22, 0.5, 9, PALE, False, PP_ALIGN.RIGHT)
        if i < 2:
            add_chevron(s, x + 3.72, 2.15, 0.34, 0.48, LINE)

    add_text(s, "解决方案矩阵", 0.6, 3.3, 2.2, 0.28, 14, WHITE, True)
    # Matrix labels
    add_rect(s, 0.6, 3.73, 2.2, 0.55, NAVY_2, line=LINE)
    add_text(s, "核心问题", 0.78, 3.9, 1.82, 0.2, 10, MUTED, True)
    add_rect(s, 2.9, 3.73, 4.65, 0.55, BLUE, line=None)
    add_text(s, "嵌入式 Harness｜运行基座", 3.12, 3.89, 4.2, 0.22, 11, NAVY, True)
    add_rect(s, 7.66, 3.73, 5.05, 0.55, TEAL, line=None)
    add_text(s, "GC-SOP Skill｜行为约束", 7.9, 3.89, 4.55, 0.22, 11, NAVY, True)
    rows = [
        ("端侧落地", "轻量化 · 事件驱动 · 资源可裁剪", "检查RAM/ROM预算与接口契约"),
        ("流程合规", "提供统一生命周期与执行接口", "编译 · 测试 · 提交门禁可执行"),
    ]
    for i, (problem, harness, sop) in enumerate(rows):
        y = 4.39 + i * 0.8
        add_rect(s, 0.6, y, 2.2, 0.69, PANEL, line=LINE)
        add_text(s, problem, 0.78, y + 0.22, 1.82, 0.23, 11, WHITE, True)
        add_rect(s, 2.9, y, 4.65, 0.69, PANEL_2, line=LINE)
        add_text(s, harness, 3.13, y + 0.22, 4.18, 0.23, 10.5, PALE)
        add_rect(s, 7.66, y, 5.05, 0.69, PANEL_2, line=LINE)
        add_text(s, sop, 7.9, y + 0.22, 4.55, 0.23, 10.5, PALE)

    add_rect(s, 0.6, 6.22, 12.11, 0.56, NAVY_2, line=TEAL)
    add_text(s, "Harness 提供“肉身”", 0.88, 6.39, 3.0, 0.22, 12, BLUE, True)
    add_text(s, "＋", 4.15, 6.35, 0.45, 0.28, 16, MUTED, True, PP_ALIGN.CENTER)
    add_text(s, "GC-SOP 提供“大脑约束”", 4.92, 6.39, 3.8, 0.22, 12, TEAL, True)
    add_text(s, "＝ AI沿正确轨道稳定交付", 9.05, 6.39, 3.2, 0.22, 12, WHITE, True)


def slide4(prs):
    s = base_slide(prs)
    add_header(s, "第二章｜解题思路与架构定义", "深度洞察与架构定义实践",
               "不是复制框架，而是把外部原理翻译为家庭端侧的工程契约。", 4)
    add_text(s, "双轨洞察", 0.58, 1.82, 1.6, 0.28, 14, WHITE, True)
    tracks = [
        ("文章 / 论文", "提炼“为什么”", "Superpowers\n流程门禁、TDD、两阶段评审", BLUE),
        ("源码级分析", "验证“怎么做”", "OpenClaw\nGateway、事件路由、模块隔离", TEAL),
    ]
    for i, (title, label, body, c) in enumerate(tracks):
        x = 0.58 + i * 3.04
        add_rect(s, x, 2.2, 2.78, 1.42, PANEL, line=c)
        add_text(s, title, x + 0.2, 2.39, 1.65, 0.25, 13, WHITE, True)
        add_rect(s, x + 1.75, 2.36, 0.81, 0.26, c)
        add_text(s, label, x + 1.79, 2.42, 0.73, 0.13, 7, NAVY, True, PP_ALIGN.CENTER)
        add_text(s, body, x + 0.2, 2.86, 2.3, 0.5, 9.5, PALE)
    add_rect(s, 0.58, 3.91, 5.82, 0.63, NAVY_2, line=ORANGE)
    add_text(s, "适配原则：保留原理 · 重写实现 · 服从端侧约束",
             0.82, 4.12, 5.35, 0.22, 10.5, ORANGE, True, PP_ALIGN.CENTER)

    add_text(s, "去黑话化的系统架构", 6.73, 1.82, 2.8, 0.28, 14, WHITE, True)
    systems = [
        ("感知子系统", "温湿度 / 人员存在\n事件标准化", BLUE),
        ("规划子系统", "状态理解 / 策略选择\n计划可解释", ORANGE),
        ("执行子系统", "设备控制 / 回执\n失败可恢复", TEAL),
    ]
    for i, (title, body, c) in enumerate(systems):
        x = 6.73 + i * 1.95
        add_rect(s, x, 2.2, 1.69, 1.5, PANEL_2, line=c)
        add_circle(s, x + 0.59, 2.38, 0.48, c, str(i + 1), NAVY, 10)
        add_text(s, title, x + 0.13, 2.96, 1.43, 0.23, 11, WHITE, True, PP_ALIGN.CENTER)
        add_text(s, body, x + 0.13, 3.27, 1.43, 0.36, 8.5, PALE, False, PP_ALIGN.CENTER)
        if i < 2:
            add_chevron(s, x + 1.72, 2.77, 0.20, 0.36, c)
    add_text(s, "统一事件", 7.92, 3.91, 0.9, 0.2, 8, MUTED, True, PP_ALIGN.CENTER)
    add_text(s, "执行指令", 9.87, 3.91, 0.9, 0.2, 8, MUTED, True, PP_ALIGN.CENTER)

    add_text(s, "架构文档必须回答的 4 个问题", 0.58, 4.9, 3.2, 0.28, 14, WHITE, True)
    questions = [
        ("边界", "谁负责、谁不负责"),
        ("接口", "输入输出与错误语义"),
        ("数据流", "事件如何贯通闭环"),
        ("约束", "资源、时序与安全"),
    ]
    for i, (title, body) in enumerate(questions):
        x = 0.58 + i * 3.04
        add_rect(s, x, 5.32, 2.78, 0.82, PANEL, line=LINE)
        add_text(s, title, x + 0.17, 5.5, 0.62, 0.22, 11, TEAL, True)
        add_text(s, body, x + 0.85, 5.5, 1.75, 0.24, 9.5, PALE)
    add_rect(s, 0.58, 6.38, 12.13, 0.46, TEAL_D)
    add_text(s, "规范驱动：架构视图 → 子系统 SDD → 代码目录 / 接口 / 测试，逐级保持一致",
             0.82, 6.51, 11.65, 0.22, 10.5, WHITE, True, PP_ALIGN.CENTER)
    add_footer(s, "参考：obra/superpowers README；OpenClaw Architecture / Multi-agent routing 文档。")


def placeholder(s, x, y, w, h, title, hint, accent=TEAL):
    shape = add_rect(s, x, y, w, h, NAVY_2, line=accent)
    shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    add_text(s, title, x + 0.2, y + 0.18, w - 0.4, 0.28, 12, WHITE, True)
    add_text(s, hint, x + 0.2, y + 0.62, w - 0.4, h - 0.78, 9, MUTED,
             False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)


def slide5_template(prs):
    s = base_slide(prs)
    add_header(s, "第三章｜GC-SOP的实践、创新与拓展", "GC-SOP体系全貌与核心创新",
               "本页为可编辑模板｜建议用“一句话定义 + 三项创新 + 价值闭环”完成表达。", 5)
    add_rect(s, 0.58, 1.82, 12.13, 0.75, PANEL, line=TEAL)
    add_text(s, "一句话定义区", 0.82, 2.02, 1.42, 0.24, 12, TEAL, True)
    add_text(s, "在此补充：GC-SOP是什么 / 编码了哪些组织资产 / 最终约束什么行为",
             2.45, 2.02, 9.85, 0.25, 10, MUTED)
    for i, (title, hint, c) in enumerate([
        ("创新点 01｜标题", "建议结构：规则对象 → 强制门禁 → 失败反馈\n可放资源预算或依赖检查示意。", BLUE),
        ("创新点 02｜标题", "建议结构：流程节点 → 验收条件 → 自动证据\n可放编译、测试、Git门禁示意。", ORANGE),
        ("创新点 03｜标题", "建议结构：输出契约 → 禁止项 → 评审收益\n可放4+1视图或UML示意。", TEAL),
    ]):
        placeholder(s, 0.58 + i * 4.06, 2.93, 3.75, 2.2, title, hint, c)
        add_circle(s, 2.1 + i * 4.06, 4.76, 0.3, c, "+", NAVY, 10)
    placeholder(s, 0.58, 5.48, 12.13, 1.1, "价值闭环 / 总结金句",
                "建议在此放置：输入规则 → AI执行 → 门禁校验 → 证据回传 → 规则迭代；或一句可被复述的结论。", TEAL)
    add_footer(s, template=True)


def slide6_template(prs):
    s = base_slide(prs)
    add_header(s, "第三章｜GC-SOP的实践、创新与拓展", "体系化Skill与实战案例",
               "本页为可编辑模板｜推荐用同一需求做 Before / After 对照，避免只讲概念。", 6)
    add_text(s, "案例输入", 0.58, 1.83, 1.1, 0.25, 12, TEAL, True)
    placeholder(s, 1.72, 1.76, 10.99, 0.62, "用户原始需求 / 场景约束",
                "例：一句自然语言需求 + 设备类型 + RTOS / 芯片 / 时延 / RAM-ROM预算。", TEAL)
    placeholder(s, 0.58, 2.68, 3.35, 2.72, "BEFORE｜传统AI输出",
                "建议填入：\n• 直接生成了什么\n• 违反了哪些端侧约束\n• 文档为何无法评审\n\n右下角可放“问题截图 / 代码片段”。", RED)
    add_chevron(s, 4.18, 3.64, 0.48, 0.78, ORANGE)
    placeholder(s, 4.89, 2.68, 3.35, 2.72, "PROCESS｜Skill调用链",
                "建议填入3—4步：\n1. 架构Skill\n2. 代码生成Skill\n3. 单测与HIL测试桩\n4. 门禁反馈与修正", ORANGE)
    add_chevron(s, 8.48, 3.64, 0.48, 0.78, TEAL)
    placeholder(s, 9.2, 2.68, 3.51, 2.72, "AFTER｜GC-SOP输出",
                "建议填入：\n• 模块划分与Harness接口\n• 合规代码与测试证据\n• 可评审文档\n\n右下角可放“通过门禁”标识。", GREEN)
    add_text(s, "关键数据", 0.58, 5.77, 1.15, 0.25, 12, WHITE, True)
    for i, label in enumerate(["指标 01", "指标 02", "指标 03"]):
        x = 1.78 + i * 3.63
        placeholder(s, x, 5.59, 3.35, 0.98, label, "填写基线 → 结果；注明样本量与统计口径。", [BLUE, TEAL, ORANGE][i])
    add_footer(s, template=True)


def slide7_template(prs):
    s = base_slide(prs)
    add_header(s, "第三章｜GC-SOP的实践、创新与拓展", "产业拓展落地场景",
               "本页为可编辑模板｜左侧绿地、右侧棕地；底部统一放量化预期与边界条件。", 7)
    add_rect(s, 0.58, 1.82, 5.82, 3.88, PANEL, line=BLUE)
    add_text(s, "SCENARIO 01", 0.85, 2.06, 1.25, 0.2, 8, BLUE, True)
    add_text(s, "0 → 1 新项目孵化", 0.85, 2.38, 2.8, 0.32, 17, WHITE, True)
    placeholder(s, 0.85, 2.91, 5.28, 1.02, "介入流程", "需求 → 架构 → Harness适配 → 代码 / 测试 → 门禁", BLUE)
    placeholder(s, 0.85, 4.18, 2.48, 1.14, "核心收益", "填写：避免何种前期腐化 / 节省何种返工。", BLUE)
    placeholder(s, 3.64, 4.18, 2.49, 1.14, "适用边界", "填写：项目阶段、技术栈、设备类型。", BLUE)

    add_rect(s, 6.89, 1.82, 5.82, 3.88, PANEL, line=ORANGE)
    add_text(s, "SCENARIO 02", 7.16, 2.06, 1.25, 0.2, 8, ORANGE, True)
    add_text(s, "历史项目重生", 7.16, 2.38, 2.8, 0.32, 17, WHITE, True)
    placeholder(s, 7.16, 2.91, 5.28, 1.02, "重构流程", "旧代码扫描 → 腐化报告 → 路径规划 → 分批改造 → 回归", ORANGE)
    placeholder(s, 7.16, 4.18, 2.48, 1.14, "核心收益", "填写：债务可视化 / 风险可控 / 资产复用。", ORANGE)
    placeholder(s, 9.95, 4.18, 2.49, 1.14, "适用边界", "填写：测试基础、耦合度、停机窗口。", ORANGE)

    add_text(s, "量化预期", 0.58, 6.02, 1.15, 0.25, 12, WHITE, True)
    for i, title in enumerate(["成功率 / 异常率", "PR审查周期", "存量改造成本"]):
        x = 1.79 + i * 3.63
        placeholder(s, x, 5.85, 3.35, 0.81, title, "填写目标值、基线、数据来源。", [TEAL, GREEN, ORANGE][i])
    add_footer(s, template=True)


def slide8(prs):
    s = base_slide(prs)
    add_header(s, "总结｜范式意义", "从“写代码”到“设计可执行的工程秩序”",
               "AI放大产能，确定性流程负责把产能转化为稳定、可审计的产业交付。", 8)
    add_text(s, "角色与研发模式的双重跃迁", 0.58, 1.82, 3.5, 0.28, 14, WHITE, True)
    shifts = [
        ("架构师角色", "写核心代码的人", "定义约束 · 设计门禁\n守护工程文化", BLUE),
        ("研发模式", "Vibe Coding\n随性生成", "Spec-Driven\nRule-Constrained", TEAL),
    ]
    for i, (title, before, after, c) in enumerate(shifts):
        y = 2.25 + i * 1.43
        add_rect(s, 0.58, y, 5.83, 1.15, PANEL, line=LINE)
        add_text(s, title, 0.82, y + 0.17, 1.2, 0.22, 10, c, True)
        add_text(s, before, 2.07, y + 0.18, 1.33, 0.48, 10, MUTED, False, PP_ALIGN.CENTER)
        add_chevron(s, 3.62, y + 0.35, 0.44, 0.42, c)
        add_text(s, after, 4.27, y + 0.17, 1.78, 0.52, 10.5, WHITE, True, PP_ALIGN.CENTER)
    add_rect(s, 0.58, 5.25, 5.83, 0.94, NAVY_2, line=ORANGE)
    add_rich_text(s, [("范式结论｜", MUTED, False), ("让AI自由生成，\n让工程结果保持确定。", ORANGE, True)],
                  0.86, 5.48, 5.25, 0.48, 15, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    add_text(s, "效能全景｜阶段性目标看板", 6.76, 1.82, 3.2, 0.28, 14, WHITE, True)
    kpis = [
        ("5.1×", "端侧Agent冷启动加速", BLUE),
        (">20%", "整体研发效能提升", TEAL),
        ("62% → 89%", "代码覆盖率", GREEN),
        (">90%", "AI代码规范符合率", ORANGE),
        ("-72%", "测试维护成本", RED),
        ("天级", "回归测试周期", TEAL),
    ]
    for i, (value, label, c) in enumerate(kpis):
        col, row = i % 2, i // 2
        x = 6.76 + col * 3.0
        y = 2.25 + row * 1.29
        add_rect(s, x, y, 2.75, 1.04, PANEL_2, line=LINE)
        add_text(s, value, x + 0.18, y + 0.16, 2.39, 0.37, 20, c, True)
        add_text(s, label, x + 0.18, y + 0.64, 2.39, 0.22, 9, PALE)
    add_rect(s, 6.76, 6.23, 5.75, 0.52, TEAL_D)
    add_text(s, "下一步：用真实项目基线验证KPI，并把复盘结果反哺Skill规则库",
             6.94, 6.38, 5.38, 0.22, 9.5, WHITE, True, PP_ALIGN.CENTER)
    add_footer(s, "注：本页数值按汇报目标口径展示，正式发布前需补充样本量、测量窗口与基线定义。")


def build():
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    prs.core_properties.title = "Agent架构从洞察到工程化落地"
    prs.core_properties.subject = "用确定性流程约束不确定性生成"
    prs.core_properties.author = "Cursor Cloud Agent"
    prs.core_properties.keywords = "Agent, Harness, GC-SOP, 嵌入式, 工程化"
    slide1(prs)
    slide2(prs)
    slide3(prs)
    slide4(prs)
    slide5_template(prs)
    slide6_template(prs)
    slide7_template(prs)
    slide8(prs)
    prs.save(OUT)
    print(f"generated: {OUT}")
    print(f"slides: {len(prs.slides)}")


if __name__ == "__main__":
    build()
