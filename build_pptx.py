"""
Zambia Agriculture PowerPoint builder.
Recreates all 7 slides from the original PDF with layout fixes on the overview slide.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
import copy

# ── colours ──────────────────────────────────────────────────────────────────
DARK_BG   = RGBColor(0x1A, 0x1A, 0x1A)   # near-black
GREEN_H   = RGBColor(0x2E, 0x7D, 0x32)   # dark green (header bars)
GREEN_L   = RGBColor(0x66, 0xBB, 0x6A)   # light green (accent text)
RED_ACC   = RGBColor(0xC6, 0x28, 0x28)   # red accent
ORANGE    = RGBColor(0xF5, 0x7C, 0x00)   # orange accent
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG  = RGBColor(0xF5, 0xF5, 0xF5)   # off-white slide bg
DARK_TEXT = RGBColor(0x21, 0x21, 0x21)
GREY_TEXT = RGBColor(0x75, 0x75, 0x75)
GREEN_BOX = RGBColor(0x33, 0x69, 0x1E)   # deep green box bg

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H

blank_layout = prs.slide_layouts[6]   # completely blank


# ── helpers ──────────────────────────────────────────────────────────────────

def add_rect(slide, l, t, w, h, fill=None, line_color=None, line_w=Pt(0)):
    shape = slide.shapes.add_shape(1, l, t, w, h)   # MSO_SHAPE_TYPE.RECTANGLE = 1
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_w
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, l, t, w, h,
             size=18, bold=False, color=WHITE, align=PP_ALIGN.LEFT,
             italic=False, wrap=True):
    txb = slide.shapes.add_textbox(l, t, w, h)
    txb.word_wrap = wrap
    tf  = txb.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.color.rgb = color
    run.font.italic = italic
    return txb


def green_header(slide, title_text):
    """Dark-green header bar across the top of a light slide."""
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.65), fill=GREEN_H)
    add_text(slide, title_text,
             Inches(0.3), Inches(0.08), Inches(12.5), Inches(0.55),
             size=24, bold=True, color=WHITE, align=PP_ALIGN.LEFT)


def kpi_card(slide, l, t, w, h,
             big_text, big_color, sub_text,
             border_color=RED_ACC, bg=WHITE):
    """Coloured-border KPI card."""
    add_rect(slide, l, t, w, h, fill=bg,
             line_color=border_color, line_w=Pt(2))
    # left accent bar
    add_rect(slide, l, t, Inches(0.06), h, fill=border_color)
    add_text(slide, big_text,
             l + Inches(0.12), t + Inches(0.08), w - Inches(0.2), Inches(0.5),
             size=30, bold=True, color=big_color)
    add_text(slide, sub_text,
             l + Inches(0.12), t + Inches(0.58), w - Inches(0.2), h - Inches(0.65),
             size=12, bold=False, color=DARK_TEXT)


def bullet_card(slide, l, t, w, h, header, bullets, target_text,
                header_bg=GREEN_BOX, label=""):
    """Dark-header card with bullet list and a target box."""
    add_rect(slide, l, t, w, h, fill=WHITE,
             line_color=RGBColor(0xCC, 0xCC, 0xCC), line_w=Pt(1))
    # label row
    if label:
        add_text(slide, label,
                 l + Inches(0.1), t + Inches(0.05), w - Inches(0.15), Inches(0.22),
                 size=9, color=GREY_TEXT)
    # header
    hh = Inches(0.38)
    hy = t + Inches(0.27) if label else t
    add_rect(slide, l, hy, w, hh, fill=header_bg)
    add_text(slide, header,
             l + Inches(0.12), hy + Inches(0.05), w - Inches(0.2), hh - Inches(0.1),
             size=13, bold=True, color=WHITE)
    # bullets
    by = hy + hh + Inches(0.08)
    bh = h - (by - t) - Inches(0.5)
    txb = slide.shapes.add_textbox(l + Inches(0.15), by, w - Inches(0.25), bh)
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"•  {b}"
        p.font.size = Pt(10)
        p.font.color.rgb = DARK_TEXT
        p.space_before = Pt(3)
    # target box
    ty = t + h - Inches(0.42)
    add_rect(slide, l + Inches(0.1), ty, w - Inches(0.2), Inches(0.36),
             fill=RGBColor(0xE8, 0xF5, 0xE9),
             line_color=GREEN_H, line_w=Pt(1))
    add_text(slide, target_text,
             l + Inches(0.18), ty + Inches(0.05), w - Inches(0.35), Inches(0.28),
             size=9, bold=True, color=GREEN_H)


def _fmt_val(v):
    """Format a number: kXX for thousands, plain digits otherwise."""
    if v >= 1000:
        return f"k{round(v / 1000)}"
    return str(v)


def horiz_bar_chart(slide, l, t, w, h, title, categories, values, highlight_idx=None,
                    bar_color=RGBColor(0x8B, 0xC3, 0x4A),
                    hi_color=RGBColor(0xC6, 0x28, 0x28)):
    """Simple horizontal bar chart drawn as rectangles (no pptx chart object)."""
    add_rect(slide, l, t, w, h, fill=WHITE,
             line_color=RGBColor(0xDD, 0xDD, 0xDD), line_w=Pt(1))
    # title
    add_text(slide, title,
             l + Inches(0.1), t + Inches(0.05), w - Inches(0.15), Inches(0.25),
             size=9, color=DARK_TEXT, align=PP_ALIGN.CENTER)
    n = len(categories)
    row_h = (h - Inches(0.35)) / n
    max_v = max(values)
    # wider label column so full country names fit
    label_col  = Inches(1.05)
    bar_area_w = w - label_col          # bars fill the rest; values go inside

    for i, (cat, val) in enumerate(zip(categories, values)):
        ry = t + Inches(0.3) + i * row_h
        color = hi_color if i == highlight_idx else bar_color
        bar_w = bar_area_w * (val / max_v)
        label_text = _fmt_val(val)

        # category label — full name, right-aligned into the label column
        add_text(slide, cat,
                 l + Inches(0.03), ry + row_h * 0.1,
                 label_col - Inches(0.06), row_h * 0.8,
                 size=7.5, color=DARK_TEXT, align=PP_ALIGN.RIGHT)

        # bar rectangle
        add_rect(slide, l + label_col, ry + row_h * 0.15,
                 bar_w, row_h * 0.7, fill=color)

        # value label — always inside bar, white text, right-aligned near bar end
        # for very short bars (< 0.32 in) anchor to bar start instead
        val_w = Inches(0.42)
        if bar_w >= Inches(0.38):
            vx = l + label_col + bar_w - val_w + Inches(0.04)
            val_align = PP_ALIGN.RIGHT
        else:
            vx = l + label_col + Inches(0.02)
            val_align = PP_ALIGN.LEFT
        add_text(slide, label_text,
                 vx, ry + row_h * 0.08,
                 val_w, row_h * 0.84,
                 size=7.5, bold=True, color=WHITE, align=val_align)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════════
s1 = prs.slides.add_slide(blank_layout)
add_rect(s1, 0, 0, SLIDE_W, SLIDE_H, fill=DARK_BG)
# green left accent bar
add_rect(s1, 0, 0, Inches(0.12), SLIDE_H, fill=GREEN_L)

add_text(s1, "Agricultural Growth",
         Inches(0.3), Inches(1.0), Inches(12), Inches(1.0),
         size=52, bold=True, color=WHITE)
add_text(s1, "Opportunities in Zambia",
         Inches(0.3), Inches(2.0), Inches(12), Inches(1.0),
         size=52, bold=True, color=GREEN_L)
add_text(s1, "An analysis of labour productivity, land utilisation and crop dependence",
         Inches(0.3), Inches(3.1), Inches(10), Inches(0.5),
         size=16, italic=True, color=RGBColor(0xAA, 0xAA, 0xAA))

# three KPI boxes
kpi_data = [
    ("57%",  "labour force in agriculture"),
    ("3%",   "agriculture's share of GDP"),
    ("70%+", "of crop output is maize"),
]
for i, (val, lbl) in enumerate(kpi_data):
    bx = Inches(0.3) + i * Inches(4.3)
    add_rect(s1, bx, Inches(4.2), Inches(4.0), Inches(1.4),
             fill=GREEN_BOX,
             line_color=GREEN_L, line_w=Pt(1))
    add_text(s1, val,
             bx + Inches(0.15), Inches(4.3), Inches(3.7), Inches(0.7),
             size=32, bold=True, color=GREEN_L, align=PP_ALIGN.CENTER)
    add_text(s1, lbl,
             bx + Inches(0.15), Inches(5.0), Inches(3.7), Inches(0.5),
             size=13, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s1, "FSIO Cohort · 2026",
         Inches(0.3), Inches(6.9), Inches(5), Inches(0.4),
         size=11, color=GREY_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Agenda
# ══════════════════════════════════════════════════════════════════════════════
s2 = prs.slides.add_slide(blank_layout)
add_rect(s2, 0, 0, SLIDE_W, SLIDE_H, fill=WHITE)
green_header(s2, "What this presentation covers")

agenda = [
    ("01", "Overview",                     "The core problem — 57% of workers, only 3% of GDP"),
    ("02", "Labour Force Efficiency",      "Why Zambia has the lowest output per worker in the region"),
    ("03", "Maize Dependence",             "How overdependence on one crop creates systemic risk"),
    ("04", "Conclusions & Recommendations","Three targeted solutions to close the productivity gap"),
]
for i, (num, title, desc) in enumerate(agenda):
    y = Inches(1.0) + i * Inches(1.45)
    # divider line
    if i > 0:
        add_rect(s2, Inches(0.3), y - Inches(0.12), Inches(12.7), Inches(0.01),
                 fill=RGBColor(0xCC, 0xCC, 0xCC))
    # circle
    circ = s2.shapes.add_shape(9, Inches(0.3), y + Inches(0.05),
                                Inches(0.7), Inches(0.7))   # 9 = oval
    circ.fill.solid(); circ.fill.fore_color.rgb = GREEN_H
    circ.line.fill.background()
    add_text(s2, num, Inches(0.3), y + Inches(0.05), Inches(0.7), Inches(0.7),
             size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s2, title, Inches(1.2), y + Inches(0.05), Inches(11), Inches(0.38),
             size=16, bold=True, color=DARK_TEXT)
    add_text(s2, desc,  Inches(1.2), y + Inches(0.43), Inches(11), Inches(0.38),
             size=12, color=GREY_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — Overview (FIXED layout)
# ══════════════════════════════════════════════════════════════════════════════
s3 = prs.slides.add_slide(blank_layout)
add_rect(s3, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BG)
green_header(s3, "Overview — the core problem")

# ── Row 1: two KPI cards + VS + two bar charts ───────────────────────────────
# 57% card
kpi_w = Inches(2.6)
kpi_h = Inches(1.9)
kpi_y = Inches(0.85)

add_rect(s3, Inches(0.25), kpi_y, kpi_w, kpi_h, fill=WHITE,
         line_color=RED_ACC, line_w=Pt(2))
add_rect(s3, Inches(0.25), kpi_y, Inches(0.07), kpi_h, fill=RED_ACC)
add_text(s3, "57%",
         Inches(0.42), kpi_y + Inches(0.12), Inches(2.3), Inches(0.75),
         size=44, bold=True, color=RED_ACC)
add_text(s3, "of the labour force",
         Inches(0.42), kpi_y + Inches(0.85), Inches(2.3), Inches(0.3),
         size=11, bold=True, color=DARK_TEXT)
add_text(s3, "work in agriculture",
         Inches(0.42), kpi_y + Inches(1.15), Inches(2.3), Inches(0.3),
         size=11, color=DARK_TEXT)

# VS — centred between the two KPI cards
vs_x = Inches(0.25) + kpi_w + Inches(0.1)
vs_w = Inches(0.55)
add_text(s3, "VS",
         vs_x, kpi_y + Inches(0.65), vs_w, Inches(0.6),
         size=18, bold=True, color=GREEN_H, align=PP_ALIGN.CENTER)

# 3% card
card2_x = vs_x + vs_w + Inches(0.1)
add_rect(s3, card2_x, kpi_y, kpi_w, kpi_h, fill=WHITE,
         line_color=GREEN_H, line_w=Pt(2))
add_rect(s3, card2_x, kpi_y, Inches(0.07), kpi_h, fill=GREEN_H)
add_text(s3, "3%",
         card2_x + Inches(0.17), kpi_y + Inches(0.12), Inches(2.3), Inches(0.75),
         size=44, bold=True, color=GREEN_H)
add_text(s3, "of GDP",
         card2_x + Inches(0.17), kpi_y + Inches(0.85), Inches(2.3), Inches(0.3),
         size=11, bold=True, color=DARK_TEXT)
add_text(s3, "comes from agriculture",
         card2_x + Inches(0.17), kpi_y + Inches(1.15), Inches(2.3), Inches(0.3),
         size=11, color=DARK_TEXT)

# ── Two bar charts — each in its own column with a gap between them ──────────
chart_y = kpi_y
chart_h = kpi_h
chart_w = Inches(2.85)
chart1_x = card2_x + kpi_w + Inches(0.35)
chart2_x = chart1_x + chart_w + Inches(0.3)   # explicit gap

horiz_bar_chart(
    s3, chart1_x, chart_y, chart_w, chart_h,
    "Arable land % of total",
    ["Malawi", "Tanzania", "Zimbabwe", "Mozambique", "Congo DR", "Zambia", "Angola"],
    [42, 15, 10, 7, 7, 5, 4],
    highlight_idx=5,
    bar_color=RGBColor(0x8B, 0xC3, 0x4A),
    hi_color=RED_ACC,
)

horiz_bar_chart(
    s3, chart2_x, chart_y, chart_w, chart_h,
    "Arable land (sq km)",
    ["Congo DR", "Tanzania", "Mozambique", "Angola", "Zimbabwe", "Malawi", "Zambia"],
    [148979, 135025, 56500, 53850, 40204, 40000, 38000],
    highlight_idx=6,
    bar_color=RGBColor(0x8B, 0xC3, 0x4A),
    hi_color=RED_ACC,
)

# ── Row 2: three insight cards ────────────────────────────────────────────────
ins_y = kpi_y + kpi_h + Inches(0.22)
ins_h = Inches(1.5)
ins_w = Inches(4.1)

insights = [
    ("20×",     RED_ACC,  "more workers than GDP share justifies"),
    ("38K SKM", ORANGE,   "arable land — same as Malawi which is 8× smaller"),
    ("Highest", GREEN_H,  "irrigation potential in SADC — largely untapped"),
]
for i, (big, col, sub) in enumerate(insights):
    ix = Inches(0.25) + i * (ins_w + Inches(0.2))
    add_rect(s3, ix, ins_y, ins_w, ins_h, fill=WHITE,
             line_color=RGBColor(0xCC, 0xCC, 0xCC), line_w=Pt(1))
    add_rect(s3, ix, ins_y, ins_w, Inches(0.06), fill=col)   # top accent bar
    add_text(s3, big,
             ix + Inches(0.15), ins_y + Inches(0.15), ins_w - Inches(0.25), Inches(0.6),
             size=26, bold=True, color=col)
    add_text(s3, sub,
             ix + Inches(0.15), ins_y + Inches(0.78), ins_w - Inches(0.25), Inches(0.65),
             size=11, color=DARK_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Labour Force Efficiency
# ══════════════════════════════════════════════════════════════════════════════
s4 = prs.slides.add_slide(blank_layout)
add_rect(s4, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BG)
green_header(s4, "Zambia has the lowest output per worker")

# bar chart (left, large)
horiz_bar_chart(
    s4,
    Inches(0.25), Inches(0.85), Inches(7.8), Inches(5.2),
    "Output per worker index — GDP% ÷ workforce%",
    ["Malawi", "Tanzania", "Mozambique", "Angola", "Zimbabwe", "Congo DR", "Zambia"],
    [39, 39, 36, 30, 29, 20, 5],
    highlight_idx=6,
    bar_color=RGBColor(0x8B, 0xC3, 0x4A),
    hi_color=RED_ACC,
)

# three stat cards (right)
stats = [
    ("0.2%", RED_ACC,  "of national budget allocated to R&D"),
    ("85%",  ORANGE,   "of agri credit goes to large-scale producers"),
    ("0.2%", RED_ACC,  "of farmers own a tractor"),
]
for i, (val, col, lbl) in enumerate(stats):
    sy = Inches(0.85) + i * Inches(1.75)
    add_rect(s4, Inches(8.35), sy, Inches(4.7), Inches(1.5), fill=WHITE,
             line_color=RGBColor(0xCC, 0xCC, 0xCC), line_w=Pt(1))
    add_rect(s4, Inches(8.35), sy, Inches(0.07), Inches(1.5), fill=col)
    add_text(s4, val,
             Inches(8.55), sy + Inches(0.1), Inches(4.4), Inches(0.7),
             size=34, bold=True, color=col)
    add_text(s4, lbl,
             Inches(8.55), sy + Inches(0.82), Inches(4.4), Inches(0.55),
             size=12, color=DARK_TEXT)

# callout box
add_rect(s4, Inches(0.25), Inches(6.15), Inches(12.8), Inches(1.1),
         fill=RGBColor(0xFF, 0xF8, 0xE1),
         line_color=ORANGE, line_w=Pt(2))
add_rect(s4, Inches(0.25), Inches(6.15), Inches(0.07), Inches(1.1), fill=ORANGE)
add_text(s4,
         "With the region's worst output per farm worker, Zambia's agricultural productivity crisis is not "
         "a land or labour problem — it is an investment and policy problem, and therefore a solvable one.",
         Inches(0.45), Inches(6.22), Inches(12.5), Inches(0.95),
         size=12, color=DARK_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Maize Dependence
# ══════════════════════════════════════════════════════════════════════════════
s5 = prs.slides.add_slide(blank_layout)
add_rect(s5, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BG)
green_header(s5, "Zambia is overdependent on maize production")

# 70%+ card
add_rect(s5, Inches(0.25), Inches(0.85), Inches(3.2), Inches(1.3), fill=WHITE,
         line_color=RED_ACC, line_w=Pt(2))
add_rect(s5, Inches(0.25), Inches(0.85), Inches(0.07), Inches(1.3), fill=RED_ACC)
add_text(s5, "70%+",  Inches(0.45), Inches(0.9),  Inches(2.9), Inches(0.7),
         size=36, bold=True, color=RED_ACC)
add_text(s5, "of total crop output is maize alone",
         Inches(0.45), Inches(1.58), Inches(2.9), Inches(0.45),
         size=11, color=DARK_TEXT)

# Rain-fed card
add_rect(s5, Inches(3.65), Inches(0.85), Inches(3.0), Inches(1.3), fill=WHITE,
         line_color=RED_ACC, line_w=Pt(2))
add_rect(s5, Inches(3.65), Inches(0.85), Inches(0.07), Inches(1.3), fill=RED_ACC)
add_text(s5, "Rain-fed", Inches(3.85), Inches(0.9), Inches(2.75), Inches(0.7),
         size=30, bold=True, color=RED_ACC)
add_text(s5, "highly vulnerable to drought & climate shocks",
         Inches(3.85), Inches(1.58), Inches(2.75), Inches(0.45),
         size=11, color=DARK_TEXT)

# Pie chart (simplified as concentric shape labels)
pie_labels = [("71% Maize", RED_ACC), ("17% Soya beans", RGBColor(0xC6, 0x28, 0x28)),
              ("5% Millet", GREY_TEXT), ("3% Rice", RGBColor(0x9E, 0x9E, 0x9E)),
              ("2% Sorghum", RGBColor(0xBD, 0xBD, 0xBD)), ("2% Wheat", RGBColor(0xE0, 0xE0, 0xE0))]
# draw a simplified pie-style legend
add_rect(s5, Inches(0.25), Inches(2.35), Inches(6.3), Inches(3.4), fill=WHITE,
         line_color=RGBColor(0xCC, 0xCC, 0xCC), line_w=Pt(1))
add_text(s5, "Area planted by crop — Zambia",
         Inches(0.4), Inches(2.45), Inches(6.0), Inches(0.3),
         size=11, color=DARK_TEXT, align=PP_ALIGN.CENTER)

# Big maize wedge indicator
add_rect(s5, Inches(0.5), Inches(2.85), Inches(4.2), Inches(0.8), fill=RED_ACC)
add_text(s5, "71% — Maize", Inches(0.6), Inches(2.87), Inches(4.0), Inches(0.7),
         size=22, bold=True, color=WHITE)
for i, (lbl, col) in enumerate(pie_labels[1:]):
    bar_w = Inches(0.6 - i * 0.05) if i < 4 else Inches(0.35)
    add_rect(s5, Inches(0.5), Inches(3.75) + i * Inches(0.3),
             bar_w, Inches(0.22), fill=col)
    add_text(s5, lbl,
             Inches(0.5) + bar_w + Inches(0.08),
             Inches(3.75) + i * Inches(0.3) - Inches(0.02),
             Inches(3.0), Inches(0.25),
             size=10, color=DARK_TEXT)

# four reason cards (right side 2x2)
reasons = [
    ("Maize is Zambia's staple food",
     "Central to food security and household nutrition nationwide."),
    ("FRA & FISP incentives",
     "Government subsidies heavily incentivise maize farming over other crops."),
    ("Rain-fed vulnerability",
     "Despite SADC's highest irrigation potential, rain-fed dependence persists."),
    ("Price distortion",
     "Government price intervention crowds out crop diversity and limits productivity."),
]
for i, (title, body) in enumerate(reasons):
    col_i = i % 2
    row_i = i // 2
    rx = Inches(6.75) + col_i * Inches(3.2)
    ry = Inches(0.85) + row_i * Inches(2.2)
    add_rect(s5, rx, ry, Inches(3.05), Inches(2.0), fill=WHITE,
             line_color=RGBColor(0xCC, 0xCC, 0xCC), line_w=Pt(1))
    add_rect(s5, rx, ry, Inches(3.05), Inches(0.06),
             fill=RED_ACC if row_i == 0 else GREEN_H)
    add_text(s5, title, rx + Inches(0.12), ry + Inches(0.12),
             Inches(2.8), Inches(0.4), size=12, bold=True, color=DARK_TEXT)
    add_text(s5, body, rx + Inches(0.12), ry + Inches(0.52),
             Inches(2.8), Inches(1.35), size=10, color=DARK_TEXT)

# callout
add_rect(s5, Inches(0.25), Inches(5.9), Inches(12.8), Inches(1.3),
         fill=RGBColor(0xFF, 0xF8, 0xE1),
         line_color=ORANGE, line_w=Pt(2))
add_rect(s5, Inches(0.25), Inches(5.9), Inches(0.07), Inches(1.3), fill=ORANGE)
add_text(s5,
         "Policy incentives that aimed to ensure food security have locked smallholder farmers into a single "
         "rain-fed crop — suppressing diversification and GDP growth.",
         Inches(0.45), Inches(5.98), Inches(12.5), Inches(1.1),
         size=12, color=DARK_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — Conclusions & Recommendations
# ══════════════════════════════════════════════════════════════════════════════
s6 = prs.slides.add_slide(blank_layout)
add_rect(s6, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BG)
green_header(s6, "Conclusions & recommendations")

# three summary KPI cards at top
top_kpis = [
    ("57%",  RED_ACC, "labour force in agriculture, only 3% of GDP"),
    ("5.1",  RED_ACC, "Zambia's output ratio vs 39 for Malawi — 8× gap"),
    ("70%+", RED_ACC, "of crop output is maize — highest monoculture in region"),
]
tk_w = Inches(4.1)
for i, (val, col, lbl) in enumerate(top_kpis):
    tx = Inches(0.25) + i * (tk_w + Inches(0.2))
    add_rect(s6, tx, Inches(0.85), tk_w, Inches(1.2), fill=WHITE,
             line_color=col, line_w=Pt(2))
    add_text(s6, val, tx + Inches(0.15), Inches(0.9), tk_w - Inches(0.25), Inches(0.6),
             size=30, bold=True, color=col)
    add_text(s6, lbl, tx + Inches(0.15), Inches(1.5), tk_w - Inches(0.25), Inches(0.45),
             size=10, color=DARK_TEXT)

# three recommendation columns
rec_data = [
    (
        "Problem — productivity gap",
        "Invest in smallholders & R&D",
        [
            "Increase R&D budget from 0.2% to at least 1% of national budget",
            "Redirect 50%+ of agricultural credit to smallholder farmers",
            "Subsidise tractor access — only 0.2% of farmers currently own one",
        ],
        "Target: match Malawi's 0.44 output ratio",
    ),
    (
        "Problem — untapped land",
        "Develop irrigation infrastructure",
        [
            "Activate SADC's highest irrigation potential — under 5% used",
            "Reduce rain-fed dependence to protect against drought seasons",
            "Prioritise smallholder irrigation over large commercial projects",
        ],
        "Target: cultivate 20%+ of arable land within 10 years",
    ),
    (
        "Problem — maize overdependence",
        "Reform FRA/FISP & diversify crops",
        [
            "Reform subsidies to incentivise soya, horticulture and cassava",
            "Develop export markets for high-value crops",
            "Reduce maize share from 70%+ to below 50% within a decade",
        ],
        "Target: maize share below 50% within 10 years",
    ),
]
col_w = Inches(4.1)
for i, (label, header, bullets, target) in enumerate(rec_data):
    cx = Inches(0.25) + i * (col_w + Inches(0.2))
    bullet_card(s6, cx, Inches(2.25), col_w, Inches(4.9),
                header, bullets, target, label=label)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — Closing statement
# ══════════════════════════════════════════════════════════════════════════════
s7 = prs.slides.add_slide(blank_layout)
add_rect(s7, 0, 0, SLIDE_W, SLIDE_H, fill=DARK_BG)
add_rect(s7, 0, 0, Inches(0.12), SLIDE_H, fill=GREEN_L)

lines = [
    ("This is not a land problem.", WHITE,  52, True),
    ("It is not a labour problem.", WHITE,  52, True),
    ("It is an investment and policy problem —", GREEN_L, 52, True),
    ("and therefore, a solvable one.", GREEN_L, 52, True),
]
for i, (txt, col, sz, bold) in enumerate(lines):
    add_text(s7, txt,
             Inches(0.3), Inches(0.6) + i * Inches(1.35),
             Inches(12.8), Inches(1.2),
             size=sz, bold=bold, color=col)

add_text(s7,
         "Malawi achieves 8× better output per farm worker with the same population.\n"
         "Zambia has the resources. What it needs is targeted reform.",
         Inches(0.3), Inches(6.0), Inches(10), Inches(0.8),
         size=14, italic=True, color=RGBColor(0xAA, 0xAA, 0xAA))

add_text(s7, "FSIO Cohort · 2026",
         Inches(0.3), Inches(7.0), Inches(5), Inches(0.35),
         size=11, color=GREY_TEXT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Sources
# ══════════════════════════════════════════════════════════════════════════════
s8 = prs.slides.add_slide(blank_layout)
add_rect(s8, 0, 0, SLIDE_W, SLIDE_H, fill=WHITE)
green_header(s8, "Sources")

sources = [
    (
        "International Growth Centre (IGC)",
        "\"How to unlock Zambia's agricultural potential\" · theigc.org · 2023",
        "Tractor ownership (0.2%), agri credit to large-scale producers (85%), "
        "maize share of crop output (70%), yield gap, fertiliser prices, "
        "climate vulnerability of smallholders (75%), arable land utilisation (15%).",
    ),
    (
        "World Bank Open Data",
        "data.worldbank.org",
        "Labour force in agriculture (% of total) · Agriculture value added (% of GDP) · "
        "Arable land (% of land area & sq. km) — used for all regional comparisons "
        "across Zambia, Malawi, Tanzania, Mozambique, Zimbabwe, Angola, Congo DR.",
    ),
    (
        "Author's own calculation",
        "Based on World Bank data above",
        "Output-per-worker index computed as: Agriculture % of GDP ÷ Agriculture % of "
        "labour force, for each country. Zambia scores 5.1 vs Malawi's 39 — an 8× gap.",
    ),
    (
        "Food and Agriculture Organisation (FAO) / SADC",
        "fao.org · sadc.int",
        "Zambia's irrigation potential — cited as highest in the SADC region, "
        "yet less than 5% currently activated.",
    ),
]

for i, (org, ref, claims) in enumerate(sources):
    sy = Inches(0.85) + i * Inches(1.55)
    # left accent bar
    add_rect(s8, Inches(0.25), sy, Inches(0.06), Inches(1.35), fill=GREEN_H)
    # org name
    add_text(s8, org,
             Inches(0.42), sy + Inches(0.05), Inches(12.5), Inches(0.32),
             size=13, bold=True, color=DARK_TEXT)
    # reference / URL line
    add_text(s8, ref,
             Inches(0.42), sy + Inches(0.36), Inches(12.5), Inches(0.25),
             size=10, italic=True, color=GREEN_H)
    # claims covered
    add_text(s8, f"Covers: {claims}",
             Inches(0.42), sy + Inches(0.60), Inches(12.5), Inches(0.65),
             size=9, color=GREY_TEXT)
    # divider
    if i < len(sources) - 1:
        add_rect(s8, Inches(0.25), sy + Inches(1.42), Inches(12.8), Inches(0.01),
                 fill=RGBColor(0xDD, 0xDD, 0xDD))

add_text(s8, "FSIO Cohort · 2026",
         Inches(0.25), Inches(7.1), Inches(5), Inches(0.3),
         size=10, color=GREY_TEXT)


# ── Save ─────────────────────────────────────────────────────────────────────
out = r"c:\Users\echileshe\Desktop\Enos Chileshe ppx\Zambia_Agriculture_Analysis_v4.pptx"
prs.save(out)
print(f"Saved: {out}")
