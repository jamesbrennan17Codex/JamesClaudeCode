"""Build the Monthly Account Research slide in S3 Connected Health style.

Produces 'GenAI for Sales and Marketing - Claude Updated.pptx' as a standalone,
fully editable 16:9 slide. Screenshot panels are recreated as native editable
shapes/text using content visible in the source screenshots, so the slide is
fully editable and self-contained.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ----- S3 palette (sampled from concept image) -----
NAVY     = RGBColor(0x0B, 0x1F, 0x3A)
NAVY_DK  = RGBColor(0x07, 0x16, 0x2B)
YELLOW   = RGBColor(0xE8, 0xB0, 0x1F)
YELLOW_S = RGBColor(0xF4, 0xC6, 0x4A)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
OFFWHITE = RGBColor(0xF7, 0xF7, 0xF7)
GREY     = RGBColor(0x4A, 0x55, 0x68)
GREY_LT  = RGBColor(0xCB, 0xD0, 0xD8)
PANEL_BG = RGBColor(0x14, 0x1A, 0x28)
PANEL_TX = RGBColor(0xE6, 0xEA, 0xF2)
PANEL_HD = RGBColor(0x9E, 0xA7, 0xB8)

# ----- presentation: 16:9 -----
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

blank = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank)

def set_bg(slide, color):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.line.fill.background()
    bg.fill.solid(); bg.fill.fore_color.rgb = color
    bg.shadow.inherit = False
    return bg

def add_rect(left, top, width, height, fill=None, line=None, line_width=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    s.shadow.inherit = False
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        if line_width is not None:
            s.line.width = line_width
    return s

def add_rounded(left, top, width, height, fill=None, line=None, line_width=None, radius=0.04):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    s.adjustments[0] = radius
    s.shadow.inherit = False
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        if line_width is not None:
            s.line.width = line_width
    return s

def add_text(left, top, width, height, text, *, size=11, bold=False, color=NAVY,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font="Calibri",
             italic=False, line_spacing=1.15):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    lines = text.split("\n") if isinstance(text, str) else text
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        f = r.font
        f.name = font
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = color
    return tb

def add_bullets(left, top, width, height, items, *, size=11, color=NAVY,
                bullet_color=YELLOW, font="Calibri", line_spacing=1.25,
                indent=Inches(0.18)):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = line_spacing
        p.space_after = Pt(4)
        r1 = p.add_run()
        r1.text = "•  "
        r1.font.name = font
        r1.font.size = Pt(size)
        r1.font.bold = True
        r1.font.color.rgb = bullet_color
        r2 = p.add_run()
        r2.text = item
        r2.font.name = font
        r2.font.size = Pt(size)
        r2.font.color.rgb = color
    return tb

# ===== Background =====
set_bg(slide, WHITE)

# ===== Header band =====
HEADER_TOP = Inches(0.35)
HEADER_LEFT = Inches(0.55)
# Yellow accent bar above title
add_rect(HEADER_LEFT, HEADER_TOP, Inches(0.55), Inches(0.06), fill=YELLOW)

# Eyebrow
add_text(HEADER_LEFT, HEADER_TOP - Inches(0.05), Inches(6), Inches(0.25),
         "MONTHLY ACCOUNT RESEARCH", size=9, bold=True, color=GREY)

# Title
add_text(HEADER_LEFT, HEADER_TOP + Inches(0.10),
         Inches(9.0), Inches(0.65),
         "Monthly Account Research",
         size=30, bold=True, color=NAVY)

# Subtitle
add_text(HEADER_LEFT, HEADER_TOP + Inches(0.75),
         Inches(9.5), Inches(0.40),
         "AI helps transform account plans from static records into living intelligence",
         size=14, color=GREY)

# ----- S3 logo treatment top-right -----
logo_left = Inches(11.55)
logo_top  = Inches(0.40)
# "S3" mark: navy "S" + yellow "3" superscript
add_text(logo_left, logo_top, Inches(0.55), Inches(0.55),
         "S", size=30, bold=True, color=NAVY, font="Calibri")
add_text(logo_left + Inches(0.36), logo_top - Inches(0.04),
         Inches(0.30), Inches(0.36),
         "3", size=18, bold=True, color=YELLOW, font="Calibri")
# CONNECTED HEALTH wordmark
add_text(logo_left + Inches(0.66), logo_top + Inches(0.07),
         Inches(1.10), Inches(0.22),
         "CONNECTED", size=9, bold=True, color=NAVY)
add_text(logo_left + Inches(0.66), logo_top + Inches(0.24),
         Inches(1.10), Inches(0.22),
         "HEALTH", size=9, bold=True, color=NAVY)

# Thin yellow divider under header
add_rect(Inches(0.55), Inches(1.45), Inches(12.23), Emu(9525), fill=YELLOW_S)

# ===== Three-column section =====
COL_TOP   = Inches(1.70)
COL_HEIGHT = Inches(2.55)
COL_GAP   = Inches(0.20)
COL_LEFT0 = Inches(0.55)
COL_WIDTH = Inches((13.333 - 0.55*2 - 0.20*2) / 3)  # ~4.0775"

def column(idx, num, header, bullets):
    left = COL_LEFT0 + (COL_WIDTH + COL_GAP) * idx
    # Card background
    add_rounded(left, COL_TOP, COL_WIDTH, COL_HEIGHT,
                fill=OFFWHITE, radius=0.04)
    # Yellow left accent strip
    add_rect(left, COL_TOP, Inches(0.08), COL_HEIGHT, fill=YELLOW)
    # Number badge
    badge_size = Inches(0.42)
    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                                   left + Inches(0.22), COL_TOP + Inches(0.20),
                                   badge_size, badge_size)
    badge.shadow.inherit = False
    badge.fill.solid(); badge.fill.fore_color.rgb = NAVY
    badge.line.fill.background()
    tf = badge.text_frame
    tf.margin_left = tf.margin_right = Inches(0.01)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = str(num)
    r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True
    r.font.color.rgb = WHITE
    # Header
    add_text(left + Inches(0.75), COL_TOP + Inches(0.18),
             COL_WIDTH - Inches(0.85), Inches(0.40),
             header, size=15, bold=True, color=NAVY)
    # Divider under header
    add_rect(left + Inches(0.22), COL_TOP + Inches(0.70),
             COL_WIDTH - Inches(0.44), Emu(6350), fill=GREY_LT)
    # Bullets
    add_bullets(left + Inches(0.22), COL_TOP + Inches(0.82),
                COL_WIDTH - Inches(0.44), COL_HEIGHT - Inches(0.95),
                bullets, size=11, color=NAVY, bullet_color=YELLOW,
                line_spacing=1.20)

column(0, 1, "Use Case", [
    "AI researches key accounts every month.",
    "Synthesizes public signals and company updates.",
    "Organizes insight for smarter account planning.",
])
column(1, 2, "What AI Produces", [
    "Company overview & performance",
    "Strategic & therapeutic priorities",
    "Digital health & technology relevance",
    "Leadership & key developments",
    "Pipeline, products & clinical progress",
    "Competitive landscape",
])
column(2, 3, "Business Value", [
    "Better prepared for account conversations",
    "Less manual research time",
    "More consistent monthly insights",
    "Easier updates and tracking",
    "Stronger account plans and decisions",
])

# ===== Screenshot proof section =====
PROOF_TOP    = Inches(4.78)
PROOF_HEIGHT = Inches(2.05)
PROOF_GAP    = Inches(0.25)
PROOF_LEFT0  = Inches(0.55)
PROOF_WIDTH  = Inches((13.333 - 0.55*2 - 0.25) / 2)  # ~6.04"

# Section label band
add_rect(Inches(0.55), PROOF_TOP - Inches(0.42),
         Inches(0.18), Inches(0.28), fill=YELLOW)
add_text(Inches(0.80), PROOF_TOP - Inches(0.46),
         Inches(4.0), Inches(0.30),
         "Example outputs",
         size=14, bold=True, color=NAVY)
add_text(Inches(4.10), PROOF_TOP - Inches(0.42),
         Inches(9.0), Inches(0.26),
         "AI-synthesized research embedded directly into Salesforce account plans",
         size=10, italic=True, color=GREY)

def screenshot_panel(idx, label, lines):
    left = PROOF_LEFT0 + (PROOF_WIDTH + PROOF_GAP) * idx
    # Label
    add_text(left, PROOF_TOP, PROOF_WIDTH, Inches(0.25),
             label, size=11, bold=True, color=NAVY)
    # Panel (dark, mimicking screenshot)
    panel_top = PROOF_TOP + Inches(0.28)
    panel_h   = PROOF_HEIGHT - Inches(0.28)
    add_rounded(left, panel_top, PROOF_WIDTH, panel_h,
                fill=PANEL_BG, radius=0.03)
    # Top bar "Research on Account"
    add_rect(left + Inches(0.04), panel_top + Inches(0.04),
             PROOF_WIDTH - Inches(0.08), Inches(0.22),
             fill=NAVY_DK)
    add_text(left + Inches(0.12), panel_top + Inches(0.04),
             PROOF_WIDTH - Inches(0.20), Inches(0.22),
             "▾  Research on Account",
             size=9, bold=True, color=PANEL_HD)
    # Body text
    body_left = left + Inches(0.16)
    body_top  = panel_top + Inches(0.32)
    tb = slide.shapes.add_textbox(body_left, body_top,
                                  PROOF_WIDTH - Inches(0.30),
                                  panel_h - Inches(0.38))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, (style, text) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.10
        if style == "h":
            p.space_before = Pt(2); p.space_after = Pt(1)
            r = p.add_run(); r.text = text
            r.font.name = "Calibri"; r.font.size = Pt(9); r.font.bold = True
            r.font.color.rgb = WHITE
        elif style == "kv":
            k, v = text
            r1 = p.add_run(); r1.text = k + "   "
            r1.font.name = "Calibri"; r1.font.size = Pt(8); r1.font.bold = True
            r1.font.color.rgb = PANEL_HD
            r2 = p.add_run(); r2.text = v
            r2.font.name = "Calibri"; r2.font.size = Pt(8)
            r2.font.color.rgb = PANEL_TX
        else:  # body
            r = p.add_run(); r.text = text
            r.font.name = "Calibri"; r.font.size = Pt(8)
            r.font.color.rgb = PANEL_TX

screenshot_panel(0, "Eli Lilly example", [
    ("h", "Date: May 2026 — Company Overview"),
    ("kv", ("Company Name", "Eli Lilly and Company")),
    ("kv", ("Headquarters", "Indianapolis, Indiana, United States")),
    ("kv", ("Founded", "1876")),
    ("kv", ("Employees", "~50,000 (~27,000 outside U.S.; ~12,000 in R&D)")),
    ("kv", ("Revenue", "Q1 2026 +56% YoY to $19.8B; 2026 guide $82.0–$85.0B")),
    ("h", "Main Therapeutic & Business Areas"),
    ("body", "Cardiometabolic — Mounjaro, Zepbound, Foundayo/orforglipron, retatrutide"),
    ("body", "Oncology — breast, blood and other tumor pipeline expansion"),
    ("body", "Immunology — Taltz, Omvoh, Ebglyss   •   Neuroscience — Kisunla"),
])

screenshot_panel(1, "Boston Scientific example", [
    ("h", "Date: May 2026 — Financial & Business Performance"),
    ("kv", ("Q1 2026 Net Sales", "$5.203B  ↑ 11.6% reported / 9.4% organic YoY")),
    ("kv", ("GAAP EPS / Adjusted EPS", "$0.90 / $0.80")),
    ("kv", ("Key Growth Drivers", "Cardiovascular ↑13.5%; MedSurg ↑7.8% reported")),
    ("h", "Strategic Initiatives"),
    ("body", "Category leadership, differentiated evidence, targeted M&A"),
    ("body", "Valencia Technologies (eCoin) — strengthens Urology franchise"),
    ("body", "Penumbra — scaled entry into mechanical thrombectomy & neurovascular"),
    ("h", "Digital Health"),
    ("body", "LATITUDE, Heart Connect, LUX-Dx ICM, myLUX App, LATITUDE Clarity"),
])

# ===== Footer callout =====
FOOTER_TOP = Inches(6.92)
# Yellow accent bar
add_rect(Inches(0.55), FOOTER_TOP, Inches(0.10), Inches(0.36), fill=YELLOW)
add_text(Inches(0.74), FOOTER_TOP - Inches(0.02),
         Inches(8.0), Inches(0.28),
         "Human reviewed before use in account planning.",
         size=12, bold=True, color=NAVY)
add_text(Inches(0.74), FOOTER_TOP + Inches(0.20),
         Inches(9.5), Inches(0.24),
         "AI-generated insights synthesized from public sources. Human judgment ensures accuracy, relevance, and compliance.",
         size=9, italic=True, color=GREY)

# Brand footer right
add_text(Inches(9.4), FOOTER_TOP + Inches(0.10),
         Inches(3.6), Inches(0.24),
         "INSIGHTS THAT DRIVE BETTER HEALTHCARE",
         size=9, bold=True, color=YELLOW, align=PP_ALIGN.RIGHT)

# Bottom navy bar (brand strip)
add_rect(0, Inches(7.40), prs.slide_width, Inches(0.10), fill=NAVY)

out = "/home/user/JamesClaudeCode/GenAI for Sales and Marketing - Claude Updated.pptx"
prs.save(out)
print("Saved:", out)
