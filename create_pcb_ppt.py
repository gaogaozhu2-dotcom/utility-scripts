from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE

# ── Constants ──────────────────────────────────────────────
W = 13.333  # slide width in inches
H = 7.5
DARK_BG   = RGBColor(0x0D, 0x1B, 0x2A)   # near-black navy
MID_BG    = RGBColor(0x14, 0x2D, 0x44)   # dark blue
ACCENT_BLUE  = RGBColor(0x2E, 0x86, 0xC1)
ACCENT_GOLD  = RGBColor(0xD4, 0xA0, 0x1E)
ACCENT_RED   = RGBColor(0xC0, 0x39, 0x2B)
ACCENT_GREEN = RGBColor(0x27, 0xAE, 0x60)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xBD, 0xC3, 0xC7)
MID_GRAY   = RGBColor(0x7F, 0x8C, 0x8D)
FONT_CN    = 'Microsoft YaHei'
FONT_EN    = 'Arial'

prs = Presentation()
prs.slide_width  = Inches(W)
prs.slide_height = Inches(H)

# ── Helpers ────────────────────────────────────────────────
def add_bg(slide, color=DARK_BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def tb(slide, l, t, w, h, text, size=12, color=WHITE, bold=False, font=FONT_CN, align=PP_ALIGN.LEFT):
    """Add a simple text box"""
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font
    p.alignment = align
    return tf

def multi(slide, l, t, w, h, lines, size=11, color=WHITE, spacing=1.3, font=FONT_CN):
    """Multi-line text box from list of strings"""
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.name = font
        p.space_after = Pt(4)
        if spacing:
            p.line_spacing = Pt(size * spacing)
    return tf

def gold_line(slide, l, t, w):
    """Add a gold horizontal divider"""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Pt(3))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ACCENT_GOLD
    shape.line.fill.background()
    return shape

def blue_line(slide, l, t, w):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Pt(2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ACCENT_BLUE
    shape.line.fill.background()
    return shape

def slide_num(slide, n):
    tb(slide, W - 0.8, H - 0.45, 0.6, 0.35, str(n), size=9, color=MID_GRAY, align=PP_ALIGN.RIGHT)

def add_chart(slide, l, t, w, h, chart_type, categories, series_data, title=None):
    """Add a native chart. series_data = [(name, values), ...]"""
    chart_data = CategoryChartData()
    chart_data.categories = categories
    for name, values in series_data:
        chart_data.add_series(name, values)

    frame = slide.shapes.add_chart(
        chart_type, Inches(l), Inches(t), Inches(w), Inches(h), chart_data)
    chart = frame.chart
    chart.has_legend = True
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(8)
    chart.legend.font.color.rgb = LIGHT_GRAY

    if title:
        chart.has_title = True
        chart.chart_title.text_frame.paragraphs[0].text = title
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(10)
        chart.chart_title.text_frame.paragraphs[0].font.color.rgb = WHITE

    # Style axes (pie chart has no category_axis)
    try:
        ax = chart.category_axis
        if ax:
            ax.tick_labels.font.size = Pt(7)
            ax.tick_labels.font.color.rgb = LIGHT_GRAY
            ax.format.line.color.rgb = MID_GRAY
    except ValueError:
        pass
    try:
        ax = chart.value_axis
        if ax:
            ax.tick_labels.font.size = Pt(7)
            ax.tick_labels.font.color.rgb = LIGHT_GRAY
            ax.format.line.color.rgb = MID_GRAY
    except ValueError:
        pass

    # Style series colors
    colors = [ACCENT_BLUE, ACCENT_GOLD, ACCENT_RED, ACCENT_GREEN, RGBColor(0x8E, 0x44, 0xAD), RGBColor(0xE6, 0x7E, 0x22)]
    for i, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = colors[i % len(colors)]

    return chart

def section_header(slide, num, title, subtitle):
    """Create a section header with large number"""
    add_bg(slide, MID_BG)
    tb(slide, 0.8, 1.5, 2, 1.5, f'0{num}', size=72, color=ACCENT_GOLD, bold=True, font=FONT_EN)
    gold_line(slide, 0.8, 3.2, 2.5)
    tb(slide, 0.8, 3.5, 10, 0.8, title, size=30, color=WHITE, bold=True)
    tb(slide, 0.8, 4.3, 10, 0.6, subtitle, size=14, color=LIGHT_GRAY)
    slide_num(slide, num)

# ═══════════════════════════════════════════════════════════════
# SLIDE 1 — 封面
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(sl)

# Decorative top bar
shape = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(W), Pt(6))
shape.fill.solid(); shape.fill.fore_color.rgb = ACCENT_GOLD; shape.line.fill.background()

tb(sl, 1.2, 1.8, 11, 0.6, 'PCB 印制电路板', size=48, color=WHITE, bold=True)
tb(sl, 1.2, 2.5, 11, 0.6, '深度研究报告', size=48, color=WHITE, bold=True)
gold_line(sl, 1.2, 3.3, 4)
tb(sl, 1.2, 3.7, 10, 0.5, '横纵分析法：百年技术演进 × 全球竞争格局', size=20, color=ACCENT_GOLD)
tb(sl, 1.2, 4.5, 10, 0.4, '从保罗·艾斯勒的"印刷电路"梦想到 AI 算力时代的"电子骨骼"', size=14, color=LIGHT_GRAY)
tb(sl, 1.2, 6.2, 5, 0.3, '2026 年 5 月', size=11, color=MID_GRAY)

# Right side decorative block
shape = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(W-2.5), Inches(0), Inches(2.5), Inches(H))
shape.fill.solid(); shape.fill.fore_color.rgb = MID_BG; shape.line.fill.background()

slide_num(sl, 1)

# ═══════════════════════════════════════════════════════════════
# SLIDE 2 — 报告概览
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.4, 10, 0.6, '报告概览：横纵分析法', size=30, color=WHITE, bold=True)
gold_line(sl, 0.8, 1.05, 3)

# Three columns
col_data = [
    ('纵向分析', '时间维度', [
        '1903-1945：从概念到军用突破',
        '1945-1970：晶体管与多层板革命',
        '1970-1990：日本崛起与SMT浪潮',
        '1990-2000：韩国、台湾接棒',
        '2000-2020：中国大陆黄金二十年',
        '2020-2026：AI 算力重塑产业',
    ]),
    ('横向分析', '空间维度', [
        '全球竞争格局：三极鼎立',
        '五家代表企业深度画像',
        '六种技术路线对比分析',
        '客户选择供应商的真实逻辑',
    ]),
    ('横纵交汇', '判断维度', [
        '历史规律：三次跃迁与三次转移',
        '当前撕裂：地域、技术、命运三重分化',
        '未来三阶段：2026-2030+展望',
        '风险与机会：国产替代深水区',
    ]),
]

for i, (title, sub, items) in enumerate(col_data):
    x = 0.6 + i * 4.1
    shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.5), Inches(3.8), Inches(5.2))
    shape.fill.solid(); shape.fill.fore_color.rgb = MID_BG; shape.line.fill.background()

    tb(sl, x+0.3, 1.7, 3.2, 0.4, title, size=18, color=ACCENT_GOLD, bold=True)
    tb(sl, x+0.3, 2.15, 3.2, 0.3, sub, size=10, color=MID_GRAY)
    blue_line(sl, x+0.3, 2.55, 1)
    multi(sl, x+0.3, 2.8, 3.2, 3.5, [f'• {it}' for it in items], size=11, color=LIGHT_GRAY)

slide_num(sl, 2)

# ═══════════════════════════════════════════════════════════════
# SLIDE 3 — 纵向分析（一）：PCB 百年发展简史
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '纵向分析（一）：PCB 百年发展简史', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

# Timeline chart
add_chart(sl, 0.8, 1.3, 6, 2.8, XL_CHART_TYPE.BAR_CLUSTERED,
    ['1903\n概念萌芽', '1936-1943\n艾斯勒发明', '1943\n二战催化', '1950s\n晶体管时代', '1960s\n多层板突破', '1970s\nCAD自动化'],
    [('技术成熟度', [15, 28, 45, 55, 72, 80])],
    title='PCB 技术演进关键节点')

# Right side key text
multi(sl, 8.2, 1.3, 4.5, 3.0, [
    '1903年，德国发明家汉森申请了',
    '   "扁平箔导体层压到绝缘板"专利，',
    '   但过于超前，未能商业化。',
    '',
    '1936年，奥地利工程师保罗·艾斯',
    '   勒提出"印刷电路"概念，因二战',
    '   流亡英国，以1英镑转让专利。',
    '',
    '1943年，美军将PCB用于紧凑型',
    '   无线电系统，实现从实验室到',
    '   战场的跨越。',
    '',
    '1960年代，多层板发明让PCB从',
    '   "被动连接件"升级为"系统级设',
    '   计要素"。',
], size=10, color=LIGHT_GRAY)

# Bottom timeline
stages = [
    ('1903-1945', '起源期', '概念→实验室'),
    ('1945-1970', '萌芽期', '晶体管+多层板'),
    ('1970-1990', '转移Ⅰ期', '日本崛起'),
    ('1990-2000', '转移Ⅱ期', '韩台接棒'),
    ('2000-2020', '黄金期', '中国世界工厂'),
    ('2020-2026', '智能期', 'AI算力骨架'),
]
for i, (year, stage, desc) in enumerate(stages):
    x = 0.6 + i * 2.15
    y = 4.6
    shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(1.95), Inches(2.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = MID_BG if i < 5 else ACCENT_BLUE
    shape.line.fill.background()
    tb(sl, x+0.15, y+0.15, 1.65, 0.35, year, size=11, color=ACCENT_GOLD, bold=True, font=FONT_EN)
    tb(sl, x+0.15, y+0.55, 1.65, 0.3, stage, size=13, color=WHITE, bold=True)
    tb(sl, x+0.15, y+1.0, 1.65, 0.3, desc, size=9, color=LIGHT_GRAY)
    # connector arrow (except last)
    if i < 5:
        tb(sl, x+1.95, y+0.8, 0.25, 0.35, '▸', size=14, color=ACCENT_GOLD, font=FONT_EN)

slide_num(sl, 3)

# ═══════════════════════════════════════════════════════════════
# SLIDE 4 — 纵向分析（二）：产业转移四波浪潮
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '纵向分析（二）：产业转移四波浪潮', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

waves = [
    ('美国 → 日本', '1970-1990', 'PCB产业从美国向日本转移。日本通产省（MITI）将电子工业列为国家战略，松下电工、三菱瓦斯化学在覆铜板领域建立壁垒。表面贴装技术（SMT）兴起，旗胜（FPC）、揖斐电（多层板）成为技术标杆。模式：纵向一体化+精益制造。', ACCENT_BLUE),
    ('日本 → 韩台', '1990-2000', '广场协议后日元升值，日本制造失去成本竞争力。台湾抓住PC产业爆发机遇：臻鼎绑定苹果、欣兴押注IC载板、健鼎主攻汽车。韩国三星电机依托财阀体系内部配套。模式：客户绑定+快速响应。', ACCENT_GREEN),
    ('全球 → 中国', '2000-2020', '加入WTO后，中国成为全球PCB制造中心。三股力量：外资涌入（鹏鼎深圳设厂）、国企改制（深南军工基因→通信、沪电绑定华为）、民营崛起（胜宏押注HDI）。完整产业链配套半径<100km。', ACCENT_GOLD),
    ('中国 → 东南亚', '2020+', '中低端产能向泰国、越南、马来西亚转移。地缘政治驱动"供应链分叉"。但高端产能（AI服务器、IC载板）反而在中国大陆进一步集中——完整的工程师团队和材料配套。', ACCENT_RED),
]

for i, (title, period, desc, color) in enumerate(waves):
    y = 1.3 + i * 1.45
    # Number circle
    shape = sl.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), Inches(y+0.1), Inches(0.45), Inches(0.45))
    shape.fill.solid(); shape.fill.fore_color.rgb = color; shape.line.fill.background()
    tf = shape.text_frame; tf.word_wrap = False
    p = tf.paragraphs[0]; p.text = str(i+1); p.font.size = Pt(16); p.font.bold = True
    p.font.color.rgb = WHITE; p.alignment = PP_ALIGN.CENTER; p.font.name = FONT_EN

    tb(sl, 1.5, y, 3, 0.35, title, size=16, color=color, bold=True)
    tb(sl, 5.5, y, 2, 0.35, period, size=11, color=MID_GRAY, font=FONT_EN)
    multi(sl, 1.5, y+0.4, 11, 0.9, [desc], size=10, color=LIGHT_GRAY, spacing=1.4)

slide_num(sl, 4)

# ═══════════════════════════════════════════════════════════════
# SLIDE 5 — 纵向分析（三）：AI时代的价值重构
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '纵向分析（三）：AI 时代的价值重构（2020-2026）', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

# Chart: AI server PCB value increase
add_chart(sl, 0.6, 1.3, 6, 2.8, XL_CHART_TYPE.COLUMN_CLUSTERED,
    ['传统服务器', 'AI服务器\n(H200)', 'AI服务器\n(GB200)', 'AI服务器\n(Rubin)'],
    [('PCB用量（相对倍数）', [1, 3.5, 4.2, 5.0]),
     ('PCB价值量（相对倍数）', [1, 8.5, 10, 12])],
    title='单台 AI 服务器 PCB 用量与价值量增长（倍）')

# Key facts on right
multi(sl, 7.8, 1.3, 5, 4.8, [
    'AI 时代的关键变化：',
    '',
    '❶ PCB 在 AI 服务器成本占比从',
    '   3%-5% 跃升至 8%-12%',
    '',
    '❷ 20层以上高多层板交期延长',
    '   至 8-12 周，供不应求',
    '',
    '❸ 技术路线剧烈分化：',
    '   · 双面板/四层板 → 价格战、亏损',
    '   · 高多层/HLC → 供不应求',
    '   · 高阶 HDI → 超额利润',
    '   · IC 载板 → 技术壁垒最高',
    '',
    '❹ PCB从"周期股"变为"成长股"',
    '   资本市场估值逻辑根本性转变',
], size=10, color=LIGHT_GRAY)

# Bottom: key financial data
multi(sl, 0.8, 4.5, 12, 2.5, [
    '2025年头部企业业绩分化（部分数据）：',
    '胜宏科技：营收 192.92亿元(+79.77%)  净利润 +273.52%  毛利率 35.22%  ── PCle 6.0、6G、高阶HDI全面领先',
    '沪电股份：营收 189.45亿元(+42%)    净利润 +47.74%   毛利率 35.48%  ── 56层HDI量产，800G交换机PCB全球龙头',
    '深南电路：营收 236.47亿元(+32.05%) 净利润 +74.47%   毛利率 35.53%  ── 78层M9级背板通过英伟达认证',
    '鹏鼎控股：营收 391.47亿元(+11.40%) 净利润 +3.25%      ── 苹果依赖度高，AI布局相对滞后',
], size=10, color=LIGHT_GRAY, spacing=1.3)

slide_num(sl, 5)

# ═══════════════════════════════════════════════════════════════
# SLIDE 6 — 横向分析（一）：全球竞争格局
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '横向分析（一）：全球 PCB 竞争格局', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

# Regional pie chart
add_chart(sl, 0.6, 1.3, 5.5, 3.0, XL_CHART_TYPE.PIE,
    ['中国大陆', '中国台湾', '日本', '韩国', '欧美'],
    [('产值占比 (%)', [52, 15, 12, 8, 13])],
    title='全球 PCB 产值地域分布（2025E，~900亿美元）')

# Right text
multi(sl, 7.2, 1.3, 5.5, 3.0, [
    '三极鼎立格局：',
    '',
    '中国大陆（>50%）：全球最大制造基地，',
    '中高端全面突破，IC载板加速追赶。',
    '',
    '中国台湾+日本+韩国（~35%）：',
    'IC载板、高阶HDI、FPC高端主导，',
    '但份额逐步被侵蚀。',
    '',
    '欧美（~13%）：军工、航空、医疗',
    '等高混合低产量利基市场。',
], size=10, color=LIGHT_GRAY)

# Bottom: bar chart - revenue comparison
add_chart(sl, 0.6, 4.5, 12, 2.6, XL_CHART_TYPE.BAR_CLUSTERED,
    ['鹏鼎控股', '东山精密', '深南电路', '沪电股份', '胜宏科技', '景旺电子', '方正科技', '兴森科技'],
    [('2025年营收（亿元）', [391.47, 401.25, 236.47, 189.45, 192.92, 188.32, 143.68, 86.51])],
    title='中国主要 PCB 企业 2025 年营收对比')

slide_num(sl, 6)

# ═══════════════════════════════════════════════════════════════
# SLIDE 7 — 横向分析（二）：五大代表企业深度对比
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '横向分析（二）：五大代表企业深度对比', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

companies = [
    ('鹏鼎控股', '全球产值冠军', 'FPC/SLP/HDI', '苹果深度绑定\n消费电子精密制造', '客户过度集中\nAI布局滞后',
     ['2017-2025连续9年全球最大', '营收391亿(+11.4%)/利润+3.25%', '80亿扩产淮安高阶PCB']),
    ('东山精密', '跨界并购玩家', 'FPC/RPCB/光模块', '唯一"光模块+AI PCB"\n协同供应', '利润率仅3.45%\n收购整合成本高',
     ['营收401亿/跨界钣金→PCB→光模块', '2016收购Multek / 2024收购索尔思', '光电互联整体方案差异化定位']),
    ('深南电路', '技术图腾', '高多层/IC载板', '50层+能力/78层M9认证\nFCBGA量产', '业务分散\n增速不及胜宏',
     ['中航工业背景/1984年成立', '营收236亿(+32%)/利润+74.47%', '国内极少数能量产FCBGA基板']),
    ('沪电股份', '通信隐形冠军', '高多层/HDI', '800G交换机PCB 45%份额\nROE>20%', 'AI转型摩擦\n技术落后胜宏6月',
     ['深耕30年/华为中兴核心供应商', '56层HDI量产/112G产品批量', '43亿投资昆山AI芯片PCB项目']),
    ('胜宏科技', 'AI头号玩家', '高阶HDI/MLPCB', 'AI服务器HDI 50%+份额\n技术代差6-12月', '客户集中AI\n估值61倍PE偏高',
     ['PCB行业最耀眼明星/2006年成立', '营收193亿(+79.8%)/利润+273.5%', 'PTFE良率85%行业平均60%']),
]

for i, (name, tag, tech, adv, risk, facts) in enumerate(companies):
    x = 0.25 + i * 2.6
    w = 2.45
    # Card background
    shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.3), Inches(w), Inches(5.8))
    shape.fill.solid(); shape.fill.fore_color.rgb = MID_BG; shape.line.fill.background()

    # Color accent for each
    colors = [ACCENT_BLUE, ACCENT_GREEN, ACCENT_GOLD, RGBColor(0x8E, 0x44, 0xAD), ACCENT_RED]
    bar = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(1.3), Inches(w), Pt(4))
    bar.fill.solid(); bar.fill.fore_color.rgb = colors[i]; bar.line.fill.background()

    tb(sl, x+0.15, 1.5, w-0.3, 0.3, name, size=14, color=WHITE, bold=True)
    tb(sl, x+0.15, 1.85, w-0.3, 0.25, tag, size=9, color=colors[i])
    tb(sl, x+0.15, 2.15, w-0.3, 0.25, f'技术：{tech}', size=8, color=MID_GRAY)

    blue_line(sl, x+0.15, 2.5, w-0.3)
    tb(sl, x+0.15, 2.65, w-0.3, 0.2, '▸ 优势', size=9, color=ACCENT_GREEN, bold=True)
    multi(sl, x+0.15, 2.9, w-0.3, 1.2, [adv], size=8, color=LIGHT_GRAY, spacing=1.3)

    tb(sl, x+0.15, 3.95, w-0.3, 0.2, '▸ 短板', size=9, color=ACCENT_RED, bold=True)
    multi(sl, x+0.15, 4.2, w-0.3, 1.0, [risk], size=8, color=LIGHT_GRAY, spacing=1.3)

    blue_line(sl, x+0.15, 5.1, w-0.3)
    multi(sl, x+0.15, 5.2, w-0.3, 1.6, [f'• {f}' for f in facts], size=7.5, color=LIGHT_GRAY, spacing=1.2)

slide_num(sl, 7)

# ═══════════════════════════════════════════════════════════════
# SLIDE 8 — 横向分析（三）：技术路线对比
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '横向分析（三）：六种技术路线对比', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

# Technology comparison chart
add_chart(sl, 0.6, 1.3, 7.5, 3.2, XL_CHART_TYPE.BAR_CLUSTERED,
    ['单/双面板', '标准多层板', '高多层板\n(HLC)', 'HDI板', '柔性板\n(FPC)', 'IC载板'],
    [('技术壁垒（1-10）', [1, 3, 7.5, 8, 7, 10]),
     ('毛利率水平（%）', [10, 20, 33, 35, 28, 42])],
    title='各技术路线壁垒与盈利能力对比')

# Right side: detailed table text
multi(sl, 8.8, 1.3, 4.2, 3.2, [
    '关键工艺参数对比：',
    '',
    '单/双面板：1-2层/100μm+线宽',
    '  应用：家电、低端消费电子',
    '',
    '标准多层板：4-16层/50-75μm',
    '  应用：工业控制、汽车、通信',
    '',
    '高多层板：18-56层/30μm',
    '  应用：AI服务器、交换机、基站',
    '',
    'HDI板：4-24层/30μm',
    '  应用：智能手机、AI加速卡',
    '',
    'IC载板：2-22层/5-8μm',
    '  应用：CPU/GPU/存储器封装',
], size=8, color=LIGHT_GRAY)

# Bottom insight box
shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(4.8), Inches(12.2), Inches(2.2))
shape.fill.solid(); shape.fill.fore_color.rgb = MID_BG; shape.line.fill.background()

multi(sl, 1.0, 5.0, 11.5, 1.8, [
    '核心洞察：',
    '● PCB行业利润分布极度不均——IC载板毛利率可达40%以上，而单面板企业毛利率常低于15%，在原材料涨价和客户压价',
    '   双重挤压下面临生存危机。',
    '● 技术路线之间的"迁移成本"极高——设备、工艺know-how、客户认证体系完全不同。一旦在某一技术路线建立优势，',
    '   后来者难以追赶。这种"路径依赖"让竞争格局具有极强的稳定性。',
    '● AI时代的技术分化正在加速：没有企业能同时在所有方向领先，行业从"综合竞争"走向"细分垄断"。',
], size=10, color=LIGHT_GRAY, spacing=1.4)

slide_num(sl, 8)

# ═══════════════════════════════════════════════════════════════
# SLIDE 9 — 横纵交汇：未来三阶段展望
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '横纵交汇：未来三阶段展望', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

phases = [
    ('短期', '2026-2027', 'AI 算力黄金窗口', ACCENT_GOLD, [
        '全球 AI 服务器出货量 CAGR >40%',
        '高多层板 & 高阶 HDI 继续供不应求',
        '上游材料（M8/M9级CCL）持续涨价',
        '胜宏、沪电、深南享受业绩+估值溢价',
    ]),
    ('中期', '2028-2030', '多驱动时代来临', ACCENT_BLUE, [
        'AI 服务器增速自然回落至 20-25%',
        '汽车电子+边缘 AI 成为新增长引擎',
        'ADAS L2→L3/L4：车用 PCB CAGR 15-20%',
        '竞争从"单点突破"转向"综合能力"',
    ]),
    ('长期', '2030 以后', '先进封装与 PCB 融合', ACCENT_RED, [
        'PCB 与半导体封装界限逐渐模糊',
        '玻璃基板、嵌入式芯片、CPO 兴起',
        '传统 PCB 企业必须向上游材料科学延伸',
        'PCB 即封装基板：范式级技术跃迁',
    ]),
]

for i, (label, period, title, color, items) in enumerate(phases):
    x = 0.6 + i * 4.15
    w = 3.95
    # Phase card
    shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.3), Inches(w), Inches(5.5))
    shape.fill.solid(); shape.fill.fore_color.rgb = MID_BG; shape.line.fill.background()

    # Header with color
    hdr = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(1.3), Inches(w), Inches(1.1))
    hdr.fill.solid(); hdr.fill.fore_color.rgb = color; hdr.line.fill.background()
    tb(sl, x+0.2, 1.4, w-0.4, 0.3, label, size=14, color=WHITE, bold=True, font=FONT_EN)
    tb(sl, x+0.2, 1.7, w-0.4, 0.3, period, size=20, color=WHITE, bold=True, font=FONT_EN)
    tb(sl, x+0.2, 2.05, w-0.4, 0.25, title, size=12, color=WHITE)

    # Items
    for j, item in enumerate(items):
        y = 2.65 + j * 0.85
        # Bullet
        tb(sl, x+0.2, y, 0.3, 0.3, '●', size=10, color=color)
        multi(sl, x+0.5, y, w-0.8, 0.7, [item], size=10, color=LIGHT_GRAY, spacing=1.3)

    # Arrow connector
    if i < 2:
        tb(sl, x+w, 3.5, 0.3, 0.5, '▸', size=28, color=MID_GRAY, font=FONT_EN)

slide_num(sl, 9)

# ═══════════════════════════════════════════════════════════════
# SLIDE 10 — 风险、机会与结语
# ═══════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tb(sl, 0.8, 0.3, 10, 0.5, '风险、机会与结语', size=28, color=WHITE, bold=True)
gold_line(sl, 0.8, 0.9, 3)

# Left column: Opportunities
shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.3), Inches(5.8), Inches(5.5))
shape.fill.solid(); shape.fill.fore_color.rgb = RGBColor(0x0A, 0x2E, 0x1A); shape.line.fill.background()
tb(sl, 0.9, 1.5, 5, 0.4, '结构性机会', size=20, color=ACCENT_GREEN, bold=True)
green_line = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(1.95), Inches(2), Pt(3))
green_line.fill.solid(); green_line.fill.fore_color.rgb = ACCENT_GREEN; green_line.line.fill.background()

multi(sl, 0.9, 2.2, 5.1, 4.3, [
    '▎国产替代深水区',
    '  IC载板（ABF）、M7+级CCL、3μm超薄铜箔',
    '  国产化率仍<30%，替代空间巨大',
    '',
    '▎AI算力军备竞赛',
    '  2025-2027年AI服务器出货量CAGR>40%',
    '  高端PCB持续供不应求，价格维持高位',
    '',
    '▎汽车电子爆发',
    '  新能源车渗透率>50%，ADAS升级L2→L4',
    '  车用PCB CAGR 15-20%，长周期锁定',
    '',
    '▎先进封装融合',
    '  FCBGA基板、玻璃基板、CPO等新技术',
    '  为PCB企业打开半导体级市场空间',
    '',
    '▎材料国产化加速',
    '  生益科技M9级CCL通过英伟达认证',
    '  南亚新材、华正新材突破高端覆铜板',
], size=10, color=LIGHT_GRAY, spacing=1.3)

# Right column: Risks
shape = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.3), Inches(5.8), Inches(5.5))
shape.fill.solid(); shape.fill.fore_color.rgb = RGBColor(0x2E, 0x0A, 0x0A); shape.line.fill.background()
tb(sl, 7.2, 1.5, 5, 0.4, '关键风险', size=20, color=ACCENT_RED, bold=True)
red_line = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7.2), Inches(1.95), Inches(2), Pt(3))
red_line.fill.solid(); red_line.fill.fore_color.rgb = ACCENT_RED; red_line.line.fill.background()

multi(sl, 7.2, 2.2, 5.1, 4.3, [
    '▎地缘政治与供应链分叉',
    '  美国限制迫使"非中国制造"供应链建设',
    '  东南亚配套不完善，短期内推高成本',
    '',
    '▎技术路线突变',
    '  CPO普及→传统高速PCB需求可能受冲击',
    '  玻璃基板→现有覆铜板体系面临颠覆',
    '',
    '▎高端产能过剩风险',
    '  百亿扩产潮若需求不及预期',
    '  2028年后可能出现阶段性过剩',
    '',
    '▎估值泡沫风险',
    '  龙头PE>60x vs 传统企业15-20x',
    '  若AI增速放缓，估值回归压力巨大',
    '',
    '▎中小企业生存危机',
    '  低端市场：价格战+原材料涨价双重挤压',
    '  行业加速出清，集中度进一步提升',
], size=10, color=LIGHT_GRAY, spacing=1.3)

# Bottom quote
shape = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(6.9), Inches(12.3), Pt(2))
shape.fill.solid(); shape.fill.fore_color.rgb = ACCENT_GOLD; shape.line.fill.background()

tb(sl, 0.8, 6.95, 12, 0.4,
    '"在算力即权力的时代，PCB，正是算力的骨骼。"',
    size=11, color=ACCENT_GOLD, font=FONT_CN, align=PP_ALIGN.CENTER)

slide_num(sl, 10)

# ── Save ───────────────────────────────────────────────────
output_path = '/Users/gaozhu/Desktop/PCB深度研究报告_横纵分析法.pptx'
prs.save(output_path)
print(f'PPT saved to: {output_path}')
print(f'Slides: {len(prs.slides)}')
