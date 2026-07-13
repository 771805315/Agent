"""Build an 8-page Draw.io-authored presentation.

The visual layout is authored as a multi-page Draw.io document, exported by
Draw.io Desktop, and then placed into PowerPoint as full-slide artwork. Slides
5–7 additionally receive editable PowerPoint text boxes for user content.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parent
DRAWIO_FILE = ROOT / "Agent架构从洞察到工程化落地.drawio"
ASSET_DIR = ROOT / "drawio_slides"
PPTX_FILE = ROOT / "Agent架构从洞察到工程化落地.pptx"

PW, PH = 1600, 900
NAVY = "#081426"
NAVY2 = "#0D2038"
PANEL = "#102943"
PANEL2 = "#143652"
TEAL = "#22D3C5"
BLUE = "#4E8CFF"
ORANGE = "#FF9D45"
RED = "#FF626D"
GREEN = "#55D68B"
WHITE = "#F7FAFC"
TEXT = "#DCE8F5"
MUTED = "#8EA6BC"
LINE = "#274866"
FONT = "Noto Sans CJK SC"


def esc_html(text: str) -> str:
    return text.replace("\n", "<br>")


class Page:
    def __init__(self, name: str):
        self.name = name
        self.diagram = ET.Element("diagram", id=f"page-{name}", name=name)
        self.model = ET.SubElement(
            self.diagram,
            "mxGraphModel",
            dx="1600",
            dy="900",
            grid="1",
            gridSize="10",
            guides="1",
            tooltips="1",
            connect="1",
            arrows="1",
            fold="1",
            page="1",
            pageScale="1",
            pageWidth=str(PW),
            pageHeight=str(PH),
            math="0",
            shadow="0",
            background=NAVY,
        )
        self.root = ET.SubElement(self.model, "root")
        ET.SubElement(self.root, "mxCell", id="0")
        ET.SubElement(self.root, "mxCell", id="1", parent="0")
        self.seq = 2
        self.rect(0, 0, PW, PH, NAVY, stroke="none", rounded=0)
        self.rect(1320, 0, 280, 150, "#0B827D", stroke="none", opacity=18, rounded=0)
        self.rect(0, 790, 260, 110, BLUE, stroke="none", opacity=8, rounded=0)

    def _id(self) -> str:
        value = str(self.seq)
        self.seq += 1
        return value

    def cell(self, value: str, x: float, y: float, w: float, h: float, style: str):
        cell = ET.SubElement(
            self.root,
            "mxCell",
            id=self._id(),
            value=value,
            style=style,
            vertex="1",
            parent="1",
        )
        ET.SubElement(
            cell, "mxGeometry", x=str(x), y=str(y), width=str(w), height=str(h), **{"as": "geometry"}
        )
        return cell

    def rect(self, x, y, w, h, fill=PANEL, stroke=LINE, rounded=1, opacity=100, radius=14):
        style = (
            f"rounded={rounded};arcSize={radius};whiteSpace=wrap;html=1;"
            f"fillColor={fill};strokeColor={stroke};opacity={opacity};"
            "shadow=0;glass=0;"
        )
        return self.cell("", x, y, w, h, style)

    def text(
        self,
        text,
        x,
        y,
        w,
        h,
        size=20,
        color=TEXT,
        bold=False,
        align="left",
        valign="top",
        spacing=0,
    ):
        value = esc_html(text)
        if bold:
            value = f"<b>{value}</b>"
        style = (
            "text;html=1;whiteSpace=wrap;overflow=hidden;rounded=0;"
            f"fontFamily={FONT};fontSize={size};fontColor={color};"
            f"align={align};verticalAlign={valign};spacing={spacing};"
            "fillColor=none;strokeColor=none;"
        )
        return self.cell(value, x, y, w, h, style)

    def circle(self, x, y, d, fill, label="", size=18, color=NAVY):
        style = (
            f"ellipse;whiteSpace=wrap;html=1;fillColor={fill};strokeColor=none;"
            f"fontFamily={FONT};fontSize={size};fontColor={color};fontStyle=1;"
            "align=center;verticalAlign=middle;"
        )
        return self.cell(label, x, y, d, d, style)

    def pill(self, text, x, y, w, h, fill, color=NAVY, size=14):
        self.rect(x, y, w, h, fill, stroke="none", rounded=1, radius=50)
        self.text(text, x, y + 1, w, h - 2, size, color, True, "center", "middle")

    def chevron(self, x, y, w, h, fill=TEAL):
        style = f"shape=chevron;html=1;fillColor={fill};strokeColor=none;"
        return self.cell("", x, y, w, h, style)

    def divider(self, x, y, w, color=LINE, height=2):
        self.rect(x, y, w, height, color, stroke="none", rounded=0)

    def header(self, chapter, title, subtitle, page):
        self.text(chapter.upper(), 66, 35, 400, 24, 13, TEAL, True)
        self.text(title, 66, 72, 1380, 52, 34, WHITE, True)
        self.text(subtitle, 68, 131, 1380, 34, 16, MUTED)
        self.text(f"{page:02d}", 1480, 36, 52, 24, 14, MUTED, True, "right")
        self.divider(66, 180, 1468)

    def footer(self, text="", template=False):
        if text:
            self.text(text, 68, 858, 1400, 18, 10, MUTED)
        if template:
            self.pill("可编辑模板", 1400, 851, 132, 28, "#0B827D", WHITE, 12)


def section_title(p: Page, text: str, x: float, y: float, w=300):
    p.text(text, x, y, w, 32, 19, WHITE, True)
    p.rect(x, y + 34, 42, 4, TEAL, stroke="none", rounded=0)


def slide1() -> Page:
    p = Page("01-时代机遇与产业鸿沟")
    p.text("AGENT ENGINEERING · 2026", 70, 42, 410, 26, 15, TEAL, True)
    p.text("Agent架构", 70, 104, 710, 66, 48, WHITE, True)
    p.text("从洞察到工程化落地", 70, 170, 760, 72, 48, WHITE, True)
    p.text("核心命题｜", 73, 258, 135, 28, 19, MUTED)
    p.text("用确定性流程，约束不确定性生成", 205, 258, 520, 30, 19, ORANGE, True)

    p.rect(930, 74, 600, 238, PANEL2, LINE)
    p.text("时代机遇", 968, 104, 150, 28, 18, TEAL, True)
    p.text("38.2万+", 968, 145, 260, 66, 42, WHITE, True)
    p.text("OpenClaw GitHub Stars\n2026.07 实时口径", 1240, 154, 245, 58, 16, MUTED)
    p.divider(968, 229, 520)
    p.text("通用Agent框架繁荣", 968, 249, 210, 25, 16, TEXT, True)
    p.text("≠", 1200, 243, 48, 34, 26, ORANGE, True, "center")
    p.text("端侧产业可落地", 1270, 249, 205, 25, 16, TEXT, True)

    section_title(p, "家庭智能体的真实约束", 70, 340)
    constraints = [
        ("1", "弱算力", "CPU / RAM / ROM", BLUE),
        ("2", "低延迟", "实时响应与闭环", TEAL),
        ("3", "高隐私", "数据尽量不出端", ORANGE),
    ]
    for i, (n, title, body, color) in enumerate(constraints):
        x = 70 + i * 274
        p.rect(x, 400, 244, 105, NAVY2, LINE)
        p.circle(x + 22, 429, 42, color, n, 16)
        p.text(title, x + 80, 419, 135, 30, 19, WHITE, True)
        p.text(body, x + 80, 455, 140, 24, 13, MUTED)

    section_title(p, "三大落地鸿沟", 70, 555)
    gaps = [
        ("01", "资源鸿沟", "云端大算力依赖\n难以进入嵌入式设备", BLUE),
        ("02", "闭环鸿沟", "感知—规划—执行\n无法形成实时主动服务", TEAL),
        ("03", "内容鸿沟", "文档堆代码与黑话\n无法指导团队协作", ORANGE),
    ]
    for i, (num, title, body, color) in enumerate(gaps):
        x = 70 + i * 498
        p.rect(x, 615, 466, 170, PANEL, LINE)
        p.text(num, x + 24, 638, 52, 24, 15, color, True)
        p.text(title, x + 88, 631, 210, 34, 23, WHITE, True)
        p.text(body, x + 24, 686, 390, 60, 16, TEXT)
        p.rect(x, 777, 466, 8, color, stroke="none", rounded=0)
    p.footer("数据源：GitHub openclaw/openclaw（2026-07-13）；25.2万为阶段性里程碑，当前约38.2万。")
    return p


def slide2() -> Page:
    p = Page("02-痛点深挖与破局目标")
    p.header(
        "第一章｜背景、痛点与目标",
        "痛点深挖：从“能生成”到“可交付”",
        "问题不在AI会不会写，而在输出能否持续满足工程契约。",
        2,
    )
    section_title(p, "内部质量的双重失控", 70, 220)
    pains = [
        ("工程质量之痛", "依赖随意引入，资源边界被击穿；\n代码风格与测试覆盖不符合既定流程。", RED, "依赖漂移"),
        ("设计失效之痛", "架构文档退化为代码流水账；\n模块边界、责任与数据契约缺失。", ORANGE, "文档失约"),
    ]
    for i, (title, body, color, tag) in enumerate(pains):
        y = 285 + i * 175
        p.rect(70, y, 610, 142, PANEL, LINE)
        p.rect(70, y, 8, 142, color, stroke="none", rounded=0)
        p.text(title, 105, y + 24, 240, 30, 22, WHITE, True)
        p.pill(tag, 535, y + 24, 110, 30, color, NAVY, 12)
        p.text(body, 105, y + 72, 520, 54, 16, TEXT)
    p.rect(70, 655, 610, 100, NAVY2, RED)
    p.text("宣战对象", 105, 679, 120, 28, 17, MUTED)
    p.text("AI输出的不可控性 × 流程不合规", 215, 677, 410, 32, 19, RED, True)

    p.chevron(712, 426, 66, 80, "#0B827D")
    p.text("破局", 704, 516, 82, 26, 14, TEAL, True, "center")
    section_title(p, "两阶段目标", 825, 220)
    goals = [
        ("01", "快速借鉴", "借助AI完成开源洞察", "Superpowers：流程门禁\nOpenClaw：松耦合与本地优先", BLUE),
        ("02", "可靠落地", "用GC-SOP固化产业规则", "从“能用”跨越到\n“符合产业标准、可持续交付”", TEAL),
    ]
    for i, (num, title, desc, example, color) in enumerate(goals):
        y = 285 + i * 194
        p.rect(825, y, 710, 160, PANEL2, LINE)
        p.circle(855, y + 32, 58, color, num, 15)
        p.text(title, 935, y + 25, 180, 34, 23, WHITE, True)
        p.text(desc, 1120, y + 30, 360, 28, 15, MUTED, False, "right")
        p.divider(935, y + 76, 550)
        p.text(example, 935, y + 95, 520, 48, 16, TEXT)
    p.rect(825, 688, 710, 67, "#0B827D", stroke="none")
    p.text("验收标准：架构可读 · 代码合规 · 测试可证 · 端侧可运行",
           850, 708, 660, 28, 17, WHITE, True, "center", "middle")
    return p


def slide3() -> Page:
    p = Page("03-核心方法论与解决方案矩阵")
    p.header(
        "第二章｜解题思路与架构定义",
        "核心方法论与解决方案矩阵",
        "先理解问题，再定义边界，最后把规范变成可执行门禁。",
        3,
    )
    stages = [
        ("01", "洞察先行", "外部最佳实践\n＋内部真实约束", BLUE),
        ("02", "架构定义", "子系统边界\n＋接口与数据流", ORANGE),
        ("03", "规范驱动", "Skill规则\n＋自动化验收", TEAL),
    ]
    for i, (num, title, body, color) in enumerate(stages):
        x = 70 + i * 500
        p.rect(x, 220, 445, 122, PANEL, color)
        p.circle(x + 24, 255, 52, color, num, 15)
        p.text(title, x + 94, 241, 190, 34, 23, WHITE, True)
        p.text(body, x + 285, 239, 130, 55, 15, TEXT, False, "right")
        if i < 2:
            p.chevron(x + 461, 260, 28, 40, LINE)
    section_title(p, "解决方案矩阵", 70, 390)
    p.rect(70, 445, 255, 58, NAVY2, LINE)
    p.text("核心问题", 95, 461, 200, 25, 17, MUTED, True)
    p.rect(340, 445, 555, 58, BLUE, stroke="none", rounded=0)
    p.text("嵌入式 Harness｜运行基座", 368, 460, 500, 27, 18, NAVY, True)
    p.rect(910, 445, 625, 58, TEAL, stroke="none", rounded=0)
    p.text("GC-SOP Skill｜行为约束", 938, 460, 560, 27, 18, NAVY, True)
    rows = [
        ("端侧落地", "轻量化 · 事件驱动 · 资源可裁剪", "检查RAM/ROM预算与接口契约"),
        ("流程合规", "提供统一生命周期与执行接口", "编译 · 测试 · 提交门禁可执行"),
    ]
    for i, (problem, harness, sop) in enumerate(rows):
        y = 518 + i * 92
        p.rect(70, y, 255, 76, PANEL, LINE, rounded=0)
        p.text(problem, 95, y + 23, 200, 28, 18, WHITE, True)
        p.rect(340, y, 555, 76, PANEL2, LINE, rounded=0)
        p.text(harness, 368, y + 23, 500, 28, 17, TEXT)
        p.rect(910, y, 625, 76, PANEL2, LINE, rounded=0)
        p.text(sop, 938, y + 23, 560, 28, 17, TEXT)
    p.rect(70, 735, 1465, 78, NAVY2, TEAL)
    p.text("Harness 提供“肉身”", 110, 758, 320, 30, 20, BLUE, True)
    p.text("＋", 455, 753, 52, 38, 27, MUTED, True, "center")
    p.text("GC-SOP 提供“大脑约束”", 535, 758, 390, 30, 20, TEAL, True)
    p.text("＝ AI沿正确轨道稳定交付", 1040, 758, 420, 30, 20, WHITE, True, "right")
    return p


def slide4() -> Page:
    p = Page("04-深度洞察与架构定义实践")
    p.header(
        "第二章｜解题思路与架构定义",
        "深度洞察与架构定义实践",
        "不是复制框架，而是把外部原理翻译为家庭端侧的工程契约。",
        4,
    )
    section_title(p, "双轨洞察", 70, 220)
    tracks = [
        ("文章 / 论文", "提炼“为什么”", "Superpowers\n流程门禁 · TDD · 两阶段评审", BLUE),
        ("源码级分析", "验证“怎么做”", "OpenClaw\nGateway · 事件路由 · 模块隔离", TEAL),
    ]
    for i, (title, tag, body, color) in enumerate(tracks):
        x = 70 + i * 360
        p.rect(x, 282, 330, 160, PANEL, color)
        p.text(title, x + 24, 305, 180, 30, 21, WHITE, True)
        p.pill(tag, x + 205, 303, 98, 28, color, NAVY, 11)
        p.text(body, x + 24, 360, 280, 60, 15, TEXT)
    p.rect(70, 468, 690, 74, NAVY2, ORANGE)
    p.text("适配原则：保留原理 · 重写实现 · 服从端侧约束",
           95, 490, 640, 30, 17, ORANGE, True, "center")

    section_title(p, "去黑话化的系统架构", 820, 220)
    systems = [
        ("感知子系统", "温湿度 / 人员存在\n事件标准化", BLUE),
        ("规划子系统", "状态理解 / 策略选择\n计划可解释", ORANGE),
        ("执行子系统", "设备控制 / 回执\n失败可恢复", TEAL),
    ]
    for i, (title, body, color) in enumerate(systems):
        x = 820 + i * 240
        p.rect(x, 282, 205, 190, PANEL2, color)
        p.circle(x + 76, 304, 52, color, str(i + 1), 16)
        p.text(title, x + 12, 370, 181, 30, 18, WHITE, True, "center")
        p.text(body, x + 12, 410, 181, 46, 13, TEXT, False, "center")
        if i < 2:
            p.chevron(x + 213, 355, 20, 36, color)
    p.text("统一事件", 1018, 490, 92, 20, 12, MUTED, True, "center")
    p.text("执行指令", 1258, 490, 92, 20, 12, MUTED, True, "center")

    section_title(p, "架构文档必须回答的 4 个问题", 70, 590, 500)
    questions = [
        ("边界", "谁负责、谁不负责"),
        ("接口", "输入输出与错误语义"),
        ("数据流", "事件如何贯通闭环"),
        ("约束", "资源、时序与安全"),
    ]
    for i, (title, body) in enumerate(questions):
        x = 70 + i * 375
        p.rect(x, 650, 342, 92, PANEL, LINE)
        p.text(title, x + 22, 678, 72, 28, 18, TEAL, True)
        p.text(body, x + 102, 678, 210, 28, 16, TEXT)
    p.rect(70, 780, 1465, 58, "#0B827D", stroke="none")
    p.text("规范驱动：架构视图 → 子系统 SDD → 代码目录 / 接口 / 测试，逐级保持一致",
           110, 796, 1385, 28, 17, WHITE, True, "center")
    p.footer("参考：obra/superpowers README；OpenClaw Architecture / Multi-agent routing 文档。")
    return p


def template_box(p: Page, x, y, w, h, title, accent):
    p.rect(x, y, w, h, NAVY2, accent)
    p.text(title, x + 24, y + 20, w - 48, 30, 19, WHITE, True)
    # Explicit content zone, deliberately blank in Draw.io.
    p.rect(x + 24, y + 64, w - 48, h - 88, "none", LINE, rounded=1, opacity=100)


def slide5() -> Page:
    p = Page("05-GC-SOP体系全貌模板")
    p.header(
        "第三章｜GC-SOP的实践、创新与拓展",
        "GC-SOP体系全貌与核心创新",
        "可编辑模板｜建议用“一句话定义 + 三项创新 + 价值闭环”完成表达。",
        5,
    )
    p.rect(70, 218, 1465, 88, PANEL, TEAL)
    p.text("一句话定义", 100, 245, 165, 28, 19, TEAL, True)
    p.rect(285, 237, 1215, 50, "none", LINE)
    for i, (title, color) in enumerate(
        [("创新点 01", BLUE), ("创新点 02", ORANGE), ("创新点 03", TEAL)]
    ):
        template_box(p, 70 + i * 500, 350, 465, 270, title, color)
    template_box(p, 70, 660, 1465, 145, "价值闭环 / 总结金句", TEAL)
    p.footer(template=True)
    return p


def slide6() -> Page:
    p = Page("06-体系化Skill与实战案例模板")
    p.header(
        "第三章｜GC-SOP的实践、创新与拓展",
        "体系化Skill与实战案例",
        "可编辑模板｜推荐用同一需求做 Before / After 对照，避免只讲概念。",
        6,
    )
    p.text("案例输入", 70, 222, 110, 26, 18, TEAL, True)
    p.rect(190, 212, 1345, 60, NAVY2, TEAL)
    p.text("点击补充：用户原始需求 / 设备类型 / RTOS与资源约束",
           220, 230, 1285, 24, 15, MUTED)
    template_box(p, 70, 310, 400, 310, "BEFORE｜传统AI输出", RED)
    p.chevron(492, 424, 46, 70, ORANGE)
    template_box(p, 560, 310, 400, 310, "PROCESS｜Skill调用链", ORANGE)
    p.chevron(982, 424, 46, 70, TEAL)
    template_box(p, 1050, 310, 485, 310, "AFTER｜GC-SOP输出", GREEN)
    p.text("关键数据", 70, 660, 110, 26, 18, WHITE, True)
    for i, (title, color) in enumerate(
        [("指标 01", BLUE), ("指标 02", TEAL), ("指标 03", ORANGE)]
    ):
        template_box(p, 190 + i * 450, 646, 420, 145, title, color)
    p.footer(template=True)
    return p


def slide7() -> Page:
    p = Page("07-产业拓展落地场景模板")
    p.header(
        "第三章｜GC-SOP的实践、创新与拓展",
        "产业拓展落地场景",
        "可编辑模板｜左侧绿地、右侧棕地；底部放量化预期与适用边界。",
        7,
    )
    for x, scenario, title, color in [
        (70, "SCENARIO 01", "0 → 1 新项目孵化", BLUE),
        (815, "SCENARIO 02", "历史项目重生", ORANGE),
    ]:
        p.rect(x, 220, 720, 440, PANEL, color)
        p.text(scenario, x + 30, 246, 160, 24, 13, color, True)
        p.text(title, x + 30, 286, 360, 40, 28, WHITE, True)
        template_box(p, x + 30, 350, 660, 130, "介入 / 重构流程", color)
        template_box(p, x + 30, 505, 310, 125, "核心收益", color)
        template_box(p, x + 380, 505, 310, 125, "适用边界", color)
    p.text("量化预期", 70, 700, 110, 26, 18, WHITE, True)
    for i, (title, color) in enumerate(
        [("成功率 / 异常率", TEAL), ("PR审查周期", GREEN), ("存量改造成本", ORANGE)]
    ):
        template_box(p, 190 + i * 450, 686, 420, 115, title, color)
    p.footer(template=True)
    return p


def slide8() -> Page:
    p = Page("08-范式转移与效能全景")
    p.header(
        "总结｜范式意义",
        "从“写代码”到“设计可执行的工程秩序”",
        "AI放大产能，确定性流程负责把产能转化为稳定、可审计的产业交付。",
        8,
    )
    section_title(p, "角色与研发模式的双重跃迁", 70, 220, 430)
    shifts = [
        ("架构师角色", "写核心代码的人", "定义约束 · 设计门禁\n守护工程文化", BLUE),
        ("研发模式", "Vibe Coding\n随性生成", "Spec-Driven\nRule-Constrained", TEAL),
    ]
    for i, (title, before, after, color) in enumerate(shifts):
        y = 286 + i * 170
        p.rect(70, y, 680, 142, PANEL, LINE)
        p.text(title, 100, y + 22, 145, 28, 17, color, True)
        p.text(before, 255, y + 28, 170, 55, 16, MUTED, False, "center")
        p.chevron(442, y + 48, 50, 44, color)
        p.text(after, 515, y + 25, 205, 62, 17, WHITE, True, "center")
    p.rect(70, 662, 680, 116, NAVY2, ORANGE)
    p.text("范式结论", 102, 684, 120, 28, 17, MUTED)
    p.text("让AI自由生成，让工程结果保持确定。", 215, 680, 500, 38, 23, ORANGE, True)

    section_title(p, "效能全景｜阶段性目标看板", 820, 220, 470)
    kpis = [
        ("5.1×", "端侧Agent冷启动加速", BLUE),
        (">20%", "整体研发效能提升", TEAL),
        ("62% → 89%", "代码覆盖率", GREEN),
        (">90%", "AI代码规范符合率", ORANGE),
        ("-72%", "测试维护成本", RED),
        ("天级", "回归测试周期", TEAL),
    ]
    for i, (value, label, color) in enumerate(kpis):
        col, row = i % 2, i // 2
        x = 820 + col * 350
        y = 286 + row * 142
        p.rect(x, y, 320, 116, PANEL2, LINE)
        p.text(value, x + 24, y + 17, 270, 42, 29, color, True)
        p.text(label, x + 24, y + 72, 270, 26, 15, TEXT)
    p.rect(820, 735, 670, 58, "#0B827D", stroke="none")
    p.text("下一步：用真实项目基线验证KPI，并把复盘结果反哺Skill规则库",
           845, 751, 620, 28, 15, WHITE, True, "center")
    p.footer("注：本页数值按汇报目标口径展示，正式发布前需补充样本量、测量窗口与基线定义。")
    return p


def write_drawio(pages: list[Page]) -> None:
    mxfile = ET.Element(
        "mxfile",
        host="Electron",
        modified="2026-07-13T06:50:00.000Z",
        agent="draw.io/30.3.6",
        version="30.3.6",
        type="device",
        compressed="false",
        pages=str(len(pages)),
    )
    for page in pages:
        mxfile.append(page.diagram)
    ET.indent(mxfile, space="  ")
    ET.ElementTree(mxfile).write(DRAWIO_FILE, encoding="utf-8", xml_declaration=True)


def find_drawio() -> str:
    candidates = [
        os.getenv("DRAWIO_BIN"),
        shutil.which("drawio"),
        shutil.which("draw.io"),
        "/tmp/squashfs-root/AppRun",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return str(candidate)
    raise RuntimeError("Draw.io Desktop CLI not found. Set DRAWIO_BIN to its executable.")


def export_pages(page_count: int) -> list[Path]:
    ASSET_DIR.mkdir(exist_ok=True)
    drawio = find_drawio()
    xvfb = shutil.which("xvfb-run")
    source_tree = ET.parse(DRAWIO_FILE)
    diagrams = source_tree.getroot().findall("diagram")
    if len(diagrams) != page_count:
        raise RuntimeError(f"Expected {page_count} Draw.io pages, found {len(diagrams)}")
    outputs = []
    for page_index, diagram in enumerate(diagrams, start=1):
        output = ASSET_DIR / f"slide-{page_index:02d}.png"
        # Draw.io Desktop intermittently returns empty data for later pages of
        # an uncompressed multi-page file. Exporting each original page through
        # a temporary one-page mxfile is deterministic and still uses Draw.io's
        # renderer for every slide.
        single = ET.Element(
            "mxfile",
            host="Electron",
            agent="draw.io/30.3.6",
            version="30.3.6",
            type="device",
            compressed="false",
            pages="1",
        )
        single.append(ET.fromstring(ET.tostring(diagram, encoding="unicode")))
        temp_source = Path("/tmp") / f"drawio-slide-{page_index:02d}.drawio"
        ET.ElementTree(single).write(temp_source, encoding="utf-8", xml_declaration=True)
        cmd = [
            drawio,
            "--no-sandbox",
            "--disable-gpu",
            "--disable-update",
            "--export",
            "--format",
            "png",
            "--width",
            str(PW),
            "--height",
            str(PH),
            "--output",
            str(output),
            str(temp_source),
        ]
        if xvfb:
            cmd = [xvfb, "-a", *cmd]
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        with Image.open(output) as exported:
            if exported.size != (PW, PH):
                if exported.width <= PW and exported.height <= PH:
                    canvas = Image.new("RGB", (PW, PH), NAVY)
                    canvas.paste(exported.convert("RGB"), ((PW - exported.width) // 2, (PH - exported.height) // 2))
                    canvas.save(output)
                else:
                    exported.convert("RGB").resize((PW, PH), Image.Resampling.LANCZOS).save(output)
        outputs.append(output)
    return outputs


def add_editable_template_fields(prs: Presentation, slide_num: int) -> None:
    slide = prs.slides[slide_num - 1]
    # Pixel coordinate regions intentionally align with blank Draw.io content zones.
    regions = {
        5: [
            (285, 237, 1215, 50, "点击补充 GC-SOP 一句话定义"),
            (94, 414, 417, 182, "点击补充创新点 01"),
            (594, 414, 417, 182, "点击补充创新点 02"),
            (1094, 414, 417, 182, "点击补充创新点 03"),
            (94, 724, 1417, 57, "点击补充价值闭环或总结金句"),
        ],
        6: [
            (220, 224, 1285, 34, "点击补充案例需求与约束"),
            (94, 374, 352, 222, "点击补充传统 AI 输出及问题"),
            (584, 374, 352, 222, "点击补充 Skill 调用链"),
            (1074, 374, 437, 222, "点击补充 GC-SOP 输出与证据"),
            (214, 710, 372, 57, "填写指标 01：基线 → 结果"),
            (664, 710, 372, 57, "填写指标 02：基线 → 结果"),
            (1114, 710, 372, 57, "填写指标 03：基线 → 结果"),
        ],
        7: [
            (124, 414, 612, 42, "点击补充 0→1 项目介入流程"),
            (124, 569, 262, 37, "点击补充核心收益"),
            (474, 569, 262, 37, "点击补充适用边界"),
            (869, 414, 612, 42, "点击补充历史项目重构流程"),
            (869, 569, 262, 37, "点击补充核心收益"),
            (1219, 569, 262, 37, "点击补充适用边界"),
            (214, 750, 372, 27, "填写目标值 / 基线 / 来源"),
            (664, 750, 372, 27, "填写目标值 / 基线 / 来源"),
            (1114, 750, 372, 27, "填写目标值 / 基线 / 来源"),
        ],
    }
    for x, y, w, h, text in regions[slide_num]:
        box = slide.shapes.add_textbox(
            Inches(x / 120), Inches(y / 120), Inches(w / 120), Inches(h / 120)
        )
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.05)
        tf.margin_top = tf.margin_bottom = Inches(0.03)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.text = text
        para.alignment = PP_ALIGN.CENTER
        run = para.runs[0]
        run.font.name = "Noto Sans CJK SC"
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor.from_string("8EA6BC")


def build_ppt(images: list[Path]) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "Agent架构从洞察到工程化落地"
    prs.core_properties.subject = "Draw.io排版版｜用确定性流程约束不确定性生成"
    prs.core_properties.author = "Cursor Cloud Agent"
    for image in images:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(str(image), 0, 0, width=prs.slide_width, height=prs.slide_height)
    for number in (5, 6, 7):
        add_editable_template_fields(prs, number)
    prs.save(PPTX_FILE)


def main() -> None:
    pages = [slide1(), slide2(), slide3(), slide4(), slide5(), slide6(), slide7(), slide8()]
    write_drawio(pages)
    images = export_pages(len(pages))
    build_ppt(images)
    print(f"Draw.io source: {DRAWIO_FILE}")
    print(f"Exported pages: {len(images)}")
    print(f"PowerPoint: {PPTX_FILE}")


if __name__ == "__main__":
    main()
