"""
生成圣迪乐村案例分析 - 第五部分「BI与决策支持」PPT（3页精简版）
配色与模板保持一致：
  - 标题条 / 正文深色: #1E2E2B
  - 章节编号亮色:      #F2A541 (橙)
  - 模块标题蓝:        #1B6CA8
  - 来源条:            #6B8F82
  - 页面浅底:          #FAF3E3
字体：标题黑体(SimHei) / 正文宋体(SimSun)，正文 14-16pt
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from copy import deepcopy
from lxml import etree

# ---- 配色 ----
C_DARK   = RGBColor(0x1E, 0x2E, 0x2B)
C_ORANGE = RGBColor(0xF2, 0xA5, 0x41)
C_BLUE   = RGBColor(0x1B, 0x6C, 0xA8)
C_GREEN  = RGBColor(0x6B, 0x8F, 0x82)
C_BG     = RGBColor(0xFA, 0xF3, 0xE3)
C_CARD   = RGBColor(0xFF, 0xFF, 0xFF)
C_LINE   = RGBColor(0xD9, 0xD0, 0xB8)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT   = RGBColor(0x1E, 0x2E, 0x2B)
C_MUTED  = RGBColor(0x55, 0x66, 0x63)

FONT_TITLE = "黑体"   # SimHei
FONT_BODY  = "宋体"   # SimSun

SLIDE_W = Inches(10)
SLIDE_H = Inches(5.625)


def set_run(run, text, *, font=FONT_BODY, size=14, color=C_TEXT, bold=False):
    run.text = text
    run.font.name = font
    # 同时设置东亚字体（中文渲染所必需）
    rPr = run._r.get_or_add_rPr()
    eastAsian = rPr.find(qn('a:ea'))
    if eastAsian is None:
        eastAsian = etree.SubElement(rPr, qn('a:ea'))
    eastAsian.set('typeface', font)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_text(slide, x, y, w, h, text, *, font=FONT_BODY, size=14, color=C_TEXT,
             bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(36000)
    tf.margin_top = tf.margin_bottom = Emu(18000)
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    set_run(p.add_run(), text, font=font, size=size, color=color, bold=bold)
    return tb


def add_rect(slide, x, y, w, h, fill, *, line=None, line_w=0.75):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(line_w)
    s.shadow.inherit = False
    return s


def add_round(slide, x, y, w, h, fill, *, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    s.adjustments[0] = 0.1
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    return s


def add_header(slide, num, title, subtitle):
    # 顶部深色标题条
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.75), C_DARK)
    # 章节编号（橙）
    tb = slide.shapes.add_textbox(Inches(0.4), Inches(0.13), Inches(0.8), Inches(0.5))
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), num, font=FONT_TITLE, size=22, color=C_ORANGE, bold=True)
    # 标题（白）
    tb = slide.shapes.add_textbox(Inches(1.05), Inches(0.14), Inches(6), Inches(0.5))
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), title, font=FONT_TITLE, size=20, color=C_WHITE, bold=True)
    # 副标题（橙）右侧
    tb = slide.shapes.add_textbox(Inches(6.0), Inches(0.21), Inches(3.8), Inches(0.4))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    set_run(p.add_run(), subtitle, font=FONT_BODY, size=14, color=C_ORANGE, bold=False)


def add_footer(slide, source_text):
    add_rect(slide, 0, Inches(5.35), SLIDE_W, Inches(0.275), C_DARK)
    tb = slide.shapes.add_textbox(Inches(0.3), Inches(5.36), Inches(9.4), Inches(0.27))
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), source_text, font=FONT_BODY, size=10, color=C_GREEN)


def add_bullet_card(slide, x, y, w, h, header_text, header_color, items, *,
                    body_size=14, header_size=16):
    # 卡片
    add_round(slide, x, y, w, h, C_CARD, line=C_LINE)
    # 头部
    tb = slide.shapes.add_textbox(x + Inches(0.15), y + Inches(0.1),
                                  w - Inches(0.3), Inches(0.4))
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), header_text, font=FONT_TITLE, size=header_size,
            color=header_color, bold=True)
    # 分隔细线
    add_rect(slide, x + Inches(0.15), y + Inches(0.55),
             w - Inches(0.3), Emu(9525), C_LINE)
    # 列表项
    tb = slide.shapes.add_textbox(x + Inches(0.15), y + Inches(0.62),
                                  w - Inches(0.3), h - Inches(0.7))
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(4)
        r1 = p.add_run()
        set_run(r1, "▸  ", font=FONT_BODY, size=body_size, color=C_ORANGE, bold=True)
        r2 = p.add_run()
        set_run(r2, item, font=FONT_BODY, size=body_size, color=C_TEXT)


# =========================================================================
# 创建 PPT
# =========================================================================
prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
blank_layout = prs.slide_layouts[6]


# ---------- 第 1 页：BI 体系总览 ----------
slide = prs.slides.add_slide(blank_layout)
add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, C_BG)
add_header(slide, "05", "BI与决策支持", "如何发挥作用")

# 引导语
add_text(slide, Inches(0.4), Inches(0.95), Inches(9.2), Inches(0.4),
         "在业财融合形成实时数据底座之后,BI让数据「开口说话」——驱动生产、财务、销售三端决策。",
         font=FONT_BODY, size=14, color=C_MUTED)

# 三张并列卡片
card_y = Inches(1.45)
card_h = Inches(2.6)
card_w = Inches(3.0)
gap = Inches(0.1)
left0 = Inches(0.35)

add_bullet_card(
    slide, left0, card_y, card_w, card_h,
    "🐣  生产端BI", C_BLUE,
    [
        "每只鸡饲料耗损实时监控",
        "产蛋率预测与异常预警",
        "牧场健康状态可视化看板",
        "IoT 鸡舍传感器数据接入",
    ]
)
add_bullet_card(
    slide, left0 + card_w + gap, card_y, card_w, card_h,
    "💰  财务BI", C_BLUE,
    [
        "每日成本损益实时可视化",
        "多维利润中心（产品/区域/渠道）",
        "蛋价波动对利润敏感性测算",
        "管理驾驶舱:经营透明",
    ]
)
add_bullet_card(
    slide, left0 + 2*(card_w + gap), card_y, card_w, card_h,
    "📈  销售BI", C_BLUE,
    [
        "实时销售 + 库存数据联动",
        "渠道动销分析与补货建议",
        "电商类目销售趋势预测",
        "促销 ROI 即时回算",
    ]
)

# 底部 BI 核心定位条
add_round(slide, Inches(0.35), Inches(4.25), Inches(9.3), Inches(0.95),
          RGBColor(0xFF, 0xF4, 0xD6), line=C_ORANGE)
tb = slide.shapes.add_textbox(Inches(0.55), Inches(4.32), Inches(8.9), Inches(0.45))
p = tb.text_frame.paragraphs[0]
set_run(p.add_run(), "BI 核心定位:", font=FONT_TITLE, size=15, color=C_DARK, bold=True)
set_run(p.add_run(), "  把分散在养殖端、业务端、财务端的实时数据,转化为「可看、可比、可预警、可决策」的管理动作。",
        font=FONT_BODY, size=14, color=C_TEXT)
tb = slide.shapes.add_textbox(Inches(0.55), Inches(4.78), Inches(8.9), Inches(0.4))
p = tb.text_frame.paragraphs[0]
set_run(p.add_run(),
        "数据驱动决策的三个关键能力:实时性(日级) · 多维性(人/物/钱) · 预测性(模型预警)",
        font=FONT_BODY, size=13, color=C_MUTED)

add_footer(slide, "来源：中华网铁骑力士数字化(2024.8) · 长江DBA案例(2024.8) · 新浪财经(2024.8)")


# ---------- 第 2 页：财务 BI 核心机制 ----------
slide = prs.slides.add_slide(blank_layout)
add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, C_BG)
add_header(slide, "05", "财务BI核心机制", "从月结报表到实时决策")

# 转型前 / 转型后 对比
add_text(slide, Inches(0.4), Inches(0.95), Inches(9.2), Inches(0.35),
         "财务BI不是另做一份报表,而是让财务数据从「事后回顾」变成「事中干预」的决策工具。",
         font=FONT_BODY, size=14, color=C_MUTED)

# 左右对比块
comp_y = Inches(1.4)
comp_h = Inches(1.05)
# 转型前
add_round(slide, Inches(0.35), comp_y, Inches(4.5), comp_h,
          RGBColor(0xFA, 0xE8, 0xE0), line=C_LINE)
tb = slide.shapes.add_textbox(Inches(0.5), comp_y + Inches(0.08),
                               Inches(4.2), Inches(0.4))
set_run(tb.text_frame.paragraphs[0].add_run(),
        "转型前  ·  月结报表模式", font=FONT_TITLE, size=15,
        color=RGBColor(0xB5, 0x4A, 0x3C), bold=True)
tb = slide.shapes.add_textbox(Inches(0.5), comp_y + Inches(0.45),
                               Inches(4.2), Inches(0.55))
p = tb.text_frame.paragraphs[0]
set_run(p.add_run(),
        "月初才能看到上月损益;成本结构不透明;高低端产品利润难追踪;决策依赖经验。",
        font=FONT_BODY, size=14, color=C_TEXT)
tb.text_frame.word_wrap = True

# 转型后
add_round(slide, Inches(5.05), comp_y, Inches(4.6), comp_h,
          RGBColor(0xE3, 0xF1, 0xE7), line=C_LINE)
tb = slide.shapes.add_textbox(Inches(5.2), comp_y + Inches(0.08),
                               Inches(4.3), Inches(0.4))
set_run(tb.text_frame.paragraphs[0].add_run(),
        "转型后  ·  财务BI 实时驾驶舱", font=FONT_TITLE, size=15,
        color=C_BLUE, bold=True)
tb = slide.shapes.add_textbox(Inches(5.2), comp_y + Inches(0.45),
                               Inches(4.3), Inches(0.55))
p = tb.text_frame.paragraphs[0]
set_run(p.add_run(),
        "日级损益与成本可视;多维度穿透分析;蛋价波动当日即可压力测试;决策由数据驱动。",
        font=FONT_BODY, size=14, color=C_TEXT)
tb.text_frame.word_wrap = True

# 三大财务BI能力卡片
cap_y = Inches(2.65)
cap_h = Inches(2.05)
cap_w = Inches(3.0)
add_bullet_card(
    slide, Inches(0.35), cap_y, cap_w, cap_h,
    "① 每日损益可视化", C_BLUE,
    [
        "饲料/人工/折旧自动归集",
        "日级成本与毛利穿透到 SKU",
        "异常波动 T+1 预警",
    ], body_size=14, header_size=15
)
add_bullet_card(
    slide, Inches(0.35) + cap_w + Inches(0.1), cap_y, cap_w, cap_h,
    "② 多维利润中心", C_BLUE,
    [
        "按产品线:鲜蛋/可生食蛋",
        "按区域:30+ 大中城市",
        "按渠道:商超/电商/团购",
    ], body_size=14, header_size=15
)
add_bullet_card(
    slide, Inches(0.35) + 2*(cap_w + Inches(0.1)), cap_y, cap_w, cap_h,
    "③ 蛋价敏感性测算", C_BLUE,
    [
        "蛋价 ±40% 周期波动建模",
        "成本-售价-利润弹性曲线",
        "支持采购/定价动态调整",
    ], body_size=14, header_size=15
)

# 底部决策示例条
add_round(slide, Inches(0.35), Inches(4.78), Inches(9.3), Inches(0.5),
          RGBColor(0xFF, 0xF4, 0xD6), line=C_ORANGE)
tb = slide.shapes.add_textbox(Inches(0.55), Inches(4.82), Inches(8.9), Inches(0.42))
p = tb.text_frame.paragraphs[0]
set_run(p.add_run(), "典型决策场景:", font=FONT_TITLE, size=14, color=C_DARK, bold=True)
set_run(p.add_run(),
        "  蛋价单周下跌 15% → BI 自动测算各渠道毛利影响 → 优先压减低毛利团购订单、加大高端可生食蛋电商投放。",
        font=FONT_BODY, size=14, color=C_TEXT)

add_footer(slide, "来源：长江DBA案例(2024.8) · 铁骑力士533项目记录(CSDN/SAP,2021) · 新浪财经(2024.8)")


# ---------- 第 3 页：AI 大模型探索 + BI 决策闭环 ----------
slide = prs.slides.add_slide(blank_layout)
add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, C_BG)
add_header(slide, "05", "AI大模型探索 + 决策闭环", "未来BI如何演进")

# 引导语
add_text(slide, Inches(0.4), Inches(0.95), Inches(9.2), Inches(0.35),
         "BI 让数据可见,AI 大模型让决策可推演——圣迪乐正在把 BI 看板升级为「会思考的智能助手」。",
         font=FONT_BODY, size=14, color=C_MUTED)

# 决策闭环图（4 个圆角块 + 箭头）
loop_y = Inches(1.45)
loop_h = Inches(0.85)
steps = [
    ("①  数据采集",    "IoT+ERP+电商\n实时回流",      RGBColor(0xE3, 0xF1, 0xE7)),
    ("②  BI 分析",     "看板/多维/\n敏感性测算",     RGBColor(0xDD, 0xEC, 0xF5)),
    ("③  AI 决策建议", "大模型预测/\n方案推荐",      RGBColor(0xFF, 0xF4, 0xD6)),
    ("④  业务反馈",    "执行结果回灌/\n模型迭代",    RGBColor(0xFA, 0xE8, 0xE0)),
]
n = len(steps)
block_w = Inches(2.05)
gap = (SLIDE_W - Inches(0.7) - block_w * n) / (n - 1)
for i, (h_text, b_text, fill) in enumerate(steps):
    x = Inches(0.35) + (block_w + gap) * i
    add_round(slide, x, loop_y, block_w, loop_h, fill, line=C_LINE)
    tb = slide.shapes.add_textbox(x + Inches(0.1), loop_y + Inches(0.06),
                                   block_w - Inches(0.2), Inches(0.32))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), h_text, font=FONT_TITLE, size=14, color=C_DARK, bold=True)
    tb = slide.shapes.add_textbox(x + Inches(0.1), loop_y + Inches(0.36),
                                   block_w - Inches(0.2), Inches(0.5))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), b_text, font=FONT_BODY, size=12, color=C_TEXT)
    # 箭头
    if i < n - 1:
        ax = x + block_w + Emu(20000)
        ay = loop_y + Inches(0.32)
        arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, ax, ay,
                                       gap - Emu(40000), Inches(0.22))
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = C_ORANGE
        arrow.line.fill.background()
        arrow.shadow.inherit = False

# 闭环回流箭头说明
add_text(slide, Inches(0.35), Inches(2.35), Inches(9.3), Inches(0.3),
         "▲  四环闭环持续迭代:数据 → 洞察 → 行动 → 反馈,BI 从「报表工具」升级为「决策引擎」。",
         font=FONT_BODY, size=12, color=C_MUTED, align=PP_ALIGN.CENTER)

# AI 大模型四大应用方向
ai_y = Inches(2.75)
ai_h = Inches(2.0)
add_round(slide, Inches(0.35), ai_y, Inches(9.3), ai_h, C_CARD, line=C_LINE)

tb = slide.shapes.add_textbox(Inches(0.55), ai_y + Inches(0.1),
                               Inches(8.9), Inches(0.4))
set_run(tb.text_frame.paragraphs[0].add_run(),
        "AI 大模型在蛋品行业的四大应用方向（铁骑力士集团总裁罗龙保 2024.8 披露）",
        font=FONT_TITLE, size=14, color=C_BLUE, bold=True)

ai_items = [
    ("🚀  生产效率",  "智能调度饲料配方、产蛋节律,降低料蛋比"),
    ("🧬  资源配置",  "种鸡/鸡舍/物流多目标协同优化"),
    ("⚠️  风险预警",  "牧场健康、产品质量多维度异常侦测"),
    ("📊  行情预测",  "蛋价走势+消费需求预测,辅助采销决策"),
]
col_w = Inches(4.4)
row_h = Inches(0.65)
for i, (h_text, b_text) in enumerate(ai_items):
    col = i % 2
    row = i // 2
    x = Inches(0.55) + col * (col_w + Inches(0.1))
    y = ai_y + Inches(0.55) + row * row_h
    tb = slide.shapes.add_textbox(x, y, col_w, Inches(0.3))
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), h_text, font=FONT_TITLE, size=14, color=C_DARK, bold=True)
    tb = slide.shapes.add_textbox(x + Inches(0.05), y + Inches(0.3),
                                   col_w, Inches(0.35))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    set_run(p.add_run(), b_text, font=FONT_BODY, size=13, color=C_TEXT)

# 小结
add_text(slide, Inches(0.4), Inches(4.83), Inches(9.2), Inches(0.45),
         "小结:BI 让圣迪乐从「看得见数据」走向「用得好数据」,这正是智能财务区别于传统财务的关键。",
         font=FONT_TITLE, size=14, color=C_DARK, bold=True, align=PP_ALIGN.CENTER)

add_footer(slide, "来源：中华网铁骑力士数字化(2024.8) · 长江DBA案例(2024.8)")


# ---------- 保存 ----------
out_path = "/home/user/ShengDiLe_Intell-Finance-Project/第五部分_BI与决策支持.pptx"
prs.save(out_path)
print(f"OK -> {out_path}")
