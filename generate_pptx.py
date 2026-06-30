"""
Generate a complete ICaP presentation PPTX for the
"First Month Survival Guide – International Students in Magdeburg" project.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# ── Colour palette ──────────────────────────────────────────────────
BG_DARK      = RGBColor(0x0F, 0x17, 0x2A)   # deep navy
BG_CARD      = RGBColor(0x16, 0x20, 0x3A)   # card bg
ACCENT       = RGBColor(0x6C, 0x63, 0xFF)   # vibrant purple
ACCENT2      = RGBColor(0x34, 0xD3, 0x99)   # mint green
AMBER        = RGBColor(0xF5, 0x9E, 0x0B)   # amber
ROSE         = RGBColor(0xEC, 0x48, 0x99)   # rose
CYAN         = RGBColor(0x06, 0xB6, 0xD4)   # cyan
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY   = RGBColor(0xA0, 0xAE, 0xC0)
MID_GRAY     = RGBColor(0x64, 0x74, 0x8B)
SLIDE_NUM_CLR = RGBColor(0x47, 0x55, 0x69)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# ── Helpers ─────────────────────────────────────────────────────────
def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_shape(slide, left, top, width, height, fill_color, corner_radius=Inches(0.15)):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()  # no border
    shape.rotation = 0.0
    # corner radius via adjustments
    if shape.adjustments:
        try:
            shape.adjustments[0] = 0.04
        except Exception:
            pass
    return shape

def add_text_box(slide, left, top, width, height):
    return slide.shapes.add_textbox(left, top, width, height)

def set_text(tf, text, font_size=18, bold=False, color=WHITE, alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return p

def add_paragraph(tf, text, font_size=16, bold=False, color=WHITE, alignment=PP_ALIGN.LEFT, space_before=Pt(4), space_after=Pt(2), font_name="Calibri"):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    p.space_before = space_before
    p.space_after = space_after
    return p

def add_bullet(tf, text, font_size=14, color=WHITE, level=0, bold=False, font_name="Calibri"):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.level = level
    p.space_before = Pt(3)
    p.space_after = Pt(2)
    return p

def add_accent_bar(slide, left, top, width=Inches(0.08), height=Inches(0.6), color=ACCENT):
    bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar

def add_slide_number(slide, num, total):
    tb = add_text_box(slide, Inches(12.0), Inches(7.0), Inches(1.2), Inches(0.35))
    set_text(tb.text_frame, f"{num} / {total}", font_size=10, color=SLIDE_NUM_CLR, alignment=PP_ALIGN.RIGHT)

def add_section_tag(slide, text, left=Inches(0.8), top=Inches(0.5), color=ACCENT):
    tb = add_text_box(slide, left, top, Inches(4.5), Inches(0.35))
    p = set_text(tb.text_frame, f"●  {text}", font_size=11, bold=True, color=color)
    p.font.name = "Calibri"

def add_title(slide, text, left=Inches(0.8), top=Inches(0.85), width=Inches(11.5), font_size=32, color=WHITE):
    tb = add_text_box(slide, left, top, width, Inches(0.7))
    set_text(tb.text_frame, text, font_size=font_size, bold=True, color=color, font_name="Calibri")

def add_subtitle_text(slide, text, left=Inches(0.8), top=Inches(1.55), width=Inches(10)):
    tb = add_text_box(slide, left, top, width, Inches(0.5))
    set_text(tb.text_frame, text, font_size=14, color=LIGHT_GRAY, font_name="Calibri")

def card_with_bullets(slide, left, top, width, height, title, bullets, accent_color=ACCENT, title_size=16, bullet_size=13):
    """Add a rounded card with a title and bullet points."""
    card = add_shape(slide, left, top, width, height, BG_CARD)
    # accent bar on left
    add_accent_bar(slide, left + Inches(0.12), top + Inches(0.18), Inches(0.06), Inches(0.45), accent_color)
    # title
    tb = add_text_box(slide, left + Inches(0.3), top + Inches(0.12), width - Inches(0.5), Inches(0.4))
    set_text(tb.text_frame, title, font_size=title_size, bold=True, color=accent_color, font_name="Calibri")
    # bullets
    tb2 = add_text_box(slide, left + Inches(0.3), top + Inches(0.55), width - Inches(0.5), height - Inches(0.65))
    tf = tb2.text_frame
    tf.word_wrap = True
    first = True
    for b in bullets:
        if first:
            set_text(tf, f"• {b}", font_size=bullet_size, color=LIGHT_GRAY, font_name="Calibri")
            first = False
        else:
            add_bullet(tf, f"• {b}", font_size=bullet_size, color=LIGHT_GRAY, font_name="Calibri")
    return card


# ── Build Presentation ──────────────────────────────────────────────
prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
blank_layout = prs.slide_layouts[6]  # blank

TOTAL_SLIDES = 14

# ════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title Slide
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

# Large decorative circle (top-right)
circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9), Inches(-1.5), Inches(5.5), Inches(5.5))
circ.fill.solid()
circ.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x4A)
circ.line.fill.background()

# Small accent circle
circ2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.6), Inches(5.5), Inches(1.2), Inches(1.2))
circ2.fill.solid()
circ2.fill.fore_color.rgb = ACCENT
circ2.line.fill.background()

# Course badge
tb = add_text_box(slide, Inches(1.2), Inches(1.5), Inches(6), Inches(0.4))
set_text(tb.text_frame, "StREaM (B.Eng.) — ICaP Module — Presentation", font_size=13, bold=False, color=ACCENT, font_name="Calibri")

# Main title
tb = add_text_box(slide, Inches(1.2), Inches(2.2), Inches(8), Inches(1.6))
tf = tb.text_frame
tf.word_wrap = True
set_text(tf, "First Month Survival Guide", font_size=44, bold=True, color=WHITE, font_name="Calibri")
add_paragraph(tf, "International Students in Magdeburg", font_size=28, bold=False, color=ACCENT2, font_name="Calibri")

# Subtitle
tb = add_text_box(slide, Inches(1.2), Inches(4.2), Inches(7), Inches(0.6))
set_text(tb.text_frame, "An interactive web application to help newly arriving students navigate\ntheir first 30 days in Magdeburg, Germany.", font_size=15, color=LIGHT_GRAY, font_name="Calibri")

# Team members placeholder
tb = add_text_box(slide, Inches(1.2), Inches(5.4), Inches(7), Inches(0.8))
tf = tb.text_frame
tf.word_wrap = True
set_text(tf, "Team Members:", font_size=13, bold=True, color=AMBER, font_name="Calibri")
add_paragraph(tf, "[Name 1]  •  [Name 2]  •  [Name 3]  •  [Name 4]", font_size=14, color=WHITE, font_name="Calibri")

# Date
tb = add_text_box(slide, Inches(1.2), Inches(6.4), Inches(5), Inches(0.35))
set_text(tb.text_frame, "April 27, 2026", font_size=12, color=MID_GRAY, font_name="Calibri")

# Product image
img_path = os.path.join(os.path.dirname(__file__), "images", "hero-magdeburg.png")
if os.path.exists(img_path):
    slide.shapes.add_picture(img_path, Inches(8.3), Inches(2.5), Inches(4.5))

add_slide_number(slide, 1, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 2 — Agenda / Overview
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "OVERVIEW")
add_title(slide, "Presentation Agenda")

items = [
    ("01", "Topic, Product & Target Group", "What we built and for whom", ACCENT),
    ("02", "Product Features & Demo", "Key features and user value", ACCENT2),
    ("03", "Team Composition & Roles", "Values, norms and Belbin® roles", AMBER),
    ("04", "Tasks & Collaboration", "Cooperative vs. collaborative work", ROSE),
    ("05", "Resources", "Time, material and persons", CYAN),
    ("06", "Implementation & Sustainability", "Distribution and monitoring", ACCENT),
    ("07", "Teamwork Reflection", "What went well, what we learned", ACCENT2),
]

for i, (num, title, desc, color) in enumerate(items):
    y = Inches(2.0) + Inches(i * 0.72)
    # number
    tb = add_text_box(slide, Inches(1.0), y, Inches(0.6), Inches(0.45))
    set_text(tb.text_frame, num, font_size=22, bold=True, color=color, font_name="Calibri")
    # title
    tb = add_text_box(slide, Inches(1.7), y, Inches(5), Inches(0.35))
    set_text(tb.text_frame, title, font_size=16, bold=True, color=WHITE, font_name="Calibri")
    # desc
    tb = add_text_box(slide, Inches(1.7), y + Inches(0.3), Inches(5), Inches(0.3))
    set_text(tb.text_frame, desc, font_size=12, color=LIGHT_GRAY, font_name="Calibri")
    # line
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.0), y + Inches(0.65), Inches(10), Pt(1))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x4A)
    line.line.fill.background()

add_slide_number(slide, 2, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 3 — Section 1: Topic & Target Group
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 1 — TOPIC & TARGET GROUP")
add_title(slide, "What Is Our Topic?")
add_subtitle_text(slide, "Easing the first-month transition for international students arriving in Magdeburg, Germany.")

card_with_bullets(slide, Inches(0.8), Inches(2.3), Inches(5.6), Inches(2.4),
    "🎯  Target Group", [
        "Newly arriving international students at OvGU and h² Magdeburg-Stendal",
        "Both EU and non-EU students from diverse cultural backgrounds",
        "Students who may not speak German and are unfamiliar with German bureaucracy",
    ], AMBER)

card_with_bullets(slide, Inches(6.8), Inches(2.3), Inches(5.6), Inches(2.4),
    "❓  Why Is It Relevant?", [
        "German bureaucracy is overwhelming (Anmeldung, Sperrkonto, health insurance…)",
        "Information is scattered across many websites, often only in German",
        "Missing deadlines can lead to fines, visa issues, or enrollment problems",
        "First impressions of a city shape the entire study-abroad experience",
    ], ROSE)

card_with_bullets(slide, Inches(0.8), Inches(5.0), Inches(11.6), Inches(2.0),
    "💡  Our Approach", [
        "Centralise ALL essential first-month information into one attractive, mobile-friendly web guide",
        "Provide a structured 30-day roadmap so students always know what to do next",
        "Include an interactive checklist with saved progress to reduce anxiety and build confidence",
    ], ACCENT)

add_slide_number(slide, 3, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 4 — Product Type & Why
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 1 — PRODUCT")
add_title(slide, "Our Product: Interactive Web Application")

# Left side — why web app
card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(5.6), Inches(3.2),
    "🌐  Why a Web Application?", [
        "Accessible on any device — phone, tablet, laptop — no installation needed",
        "Students can access it the moment they land, even without a German SIM card (via Wi-Fi)",
        "Easy to update with new information each semester",
        "Links directly to official sources (OvGU, Studentenwerk, MVB)",
        "Alternative considered: PDF guide — rejected because not interactive, not easily updated",
        "Alternative considered: mobile app — rejected because requires download, platform-specific",
    ], ACCENT2, bullet_size=12)

# Right side — product image
card = add_shape(slide, Inches(6.8), Inches(2.2), Inches(5.8), Inches(3.2), BG_CARD)
student_img = os.path.join(os.path.dirname(__file__), "images", "student-life.png")
if os.path.exists(student_img):
    slide.shapes.add_picture(student_img, Inches(7.0), Inches(2.4), Inches(5.4))

# Bottom bar — link placeholder
card_with_bullets(slide, Inches(0.8), Inches(5.7), Inches(11.8), Inches(1.3),
    "🔗  Product Link", [
        "[Insert your hosted website URL here, e.g. https://your-team.github.io/magdeburg-guide]",
        "Scan the QR code → [Add QR code image to this slide in PowerPoint]",
    ], AMBER)

add_slide_number(slide, 4, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 5 — Product Features & User Value
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 1 — FEATURES & USER VALUE")
add_title(slide, "Key Features & User Value")

features = [
    ("📅", "30-Day Roadmap", "Week-by-week timeline covering\narrival, settling, social & thriving", ACCENT),
    ("📋", "Interactive Checklist", "20 trackable items with progress bar.\nData saved in browser automatically.", ACCENT2),
    ("📝", "Essential Guides", "Registration, banking, housing,\ntransport, food, healthcare", AMBER),
    ("📱", "Digital Toolkit", "12 must-have apps (MVB, DeepL,\nDoctolib, WG-Gesucht…)", ROSE),
    ("❓", "FAQ Section", "7 common questions answered:\njobs, safety, food, German…", CYAN),
    ("🚨", "Emergency Info", "112, 110, 116 117 — key contacts\nalways one scroll away", RGBColor(0xEF, 0x44, 0x44)),
]

for i, (emoji, title, desc, color) in enumerate(features):
    col = i % 3
    row = i // 3
    x = Inches(0.8) + Inches(col * 4.1)
    y = Inches(2.2) + Inches(row * 2.5)
    
    card = add_shape(slide, x, y, Inches(3.8), Inches(2.2), BG_CARD)
    add_accent_bar(slide, x + Inches(0.12), y + Inches(0.15), Inches(0.06), Inches(0.5), color)
    
    # Emoji
    tb = add_text_box(slide, x + Inches(0.35), y + Inches(0.12), Inches(0.5), Inches(0.5))
    set_text(tb.text_frame, emoji, font_size=24, color=WHITE)
    
    # Title
    tb = add_text_box(slide, x + Inches(0.85), y + Inches(0.15), Inches(2.7), Inches(0.35))
    set_text(tb.text_frame, title, font_size=15, bold=True, color=color, font_name="Calibri")
    
    # Desc
    tb = add_text_box(slide, x + Inches(0.35), y + Inches(0.7), Inches(3.2), Inches(1.3))
    set_text(tb.text_frame, desc, font_size=12, color=LIGHT_GRAY, font_name="Calibri")

# User value callout
tb = add_text_box(slide, Inches(0.8), Inches(7.0), Inches(11.5), Inches(0.35))
set_text(tb.text_frame, "User Value:  Saves time  •  Reduces anxiety  •  Prevents costly mistakes  •  Empowers independence", font_size=13, bold=True, color=ACCENT2, alignment=PP_ALIGN.CENTER, font_name="Calibri")

add_slide_number(slide, 5, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 6 — Section 2: Team Values & Norms
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 2 — TEAM VALUES & NORMS")
add_title(slide, "Team Composition, Values & Norms")

card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(5.6), Inches(2.5),
    "🤝  Our Team Values", [
        "Mutual respect — every opinion is valued equally",
        "Reliability — delivering what we promised, on time",
        "Open-mindedness — embracing diverse perspectives and ideas",
        "Constructive communication — honest feedback without personal attacks",
    ], ACCENT2)

card_with_bullets(slide, Inches(6.8), Inches(2.2), Inches(5.6), Inches(2.5),
    "📏  Our Team Norms (Rules)", [
        'Norm 1: "Notify the team 24h in advance if unable to attend a meeting" (based on: reliability)',
        'Norm 2: "Listen without interrupting; respond after the speaker finishes" (based on: respect)',
        'Norm 3: "All deliverables are submitted 1 day before the internal deadline" (based on: reliability)',
        'Norm 4: "Give feedback on ideas, not on people" (based on: constructive communication)',
    ], AMBER, bullet_size=12)

# Note box
tb = add_text_box(slide, Inches(0.8), Inches(5.0), Inches(11.6), Inches(0.5))
tf = tb.text_frame
tf.word_wrap = True
set_text(tf, "⚠️  Replace the placeholder norms above with your actual team agreements.", font_size=12, bold=False, color=AMBER, font_name="Calibri")

add_slide_number(slide, 6, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 7 — Team Roles (Belbin®)
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 2 — TEAM ROLES")
add_title(slide, "Belbin® Team Roles")
add_subtitle_text(slide, "Each team member's primary Belbin® role and their contribution to the project.")

roles = [
    ("[Name 1]", "Implementer", "Turned ideas into practical action plans.\nCoded the HTML structure and interactive features.", ACCENT),
    ("[Name 2]", "Coordinator", "Clarified goals and delegated tasks.\nManaged the project timeline and meetings.", ACCENT2),
    ("[Name 3]", "Plant", "Generated creative ideas for the product design.\nProposed the 30-day roadmap concept.", AMBER),
    ("[Name 4]", "Resource Investigator", "Researched content (housing, banking, healthcare).\nIdentified official sources and verified data.", ROSE),
]

for i, (name, role, desc, color) in enumerate(roles):
    x = Inches(0.8) + Inches(i * 3.15)
    y = Inches(2.4)
    
    card = add_shape(slide, x, y, Inches(2.9), Inches(4.0), BG_CARD)
    
    # Avatar circle
    avatar = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.95), y + Inches(0.2), Inches(1.0), Inches(1.0))
    avatar.fill.solid()
    avatar.fill.fore_color.rgb = color
    avatar.line.fill.background()
    tb = add_text_box(slide, x + Inches(0.95), y + Inches(0.35), Inches(1.0), Inches(0.7))
    set_text(tb.text_frame, "👤", font_size=28, color=WHITE, alignment=PP_ALIGN.CENTER)
    
    # Name
    tb = add_text_box(slide, x + Inches(0.15), y + Inches(1.3), Inches(2.6), Inches(0.35))
    set_text(tb.text_frame, name, font_size=14, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER, font_name="Calibri")
    
    # Role tag
    tb = add_text_box(slide, x + Inches(0.15), y + Inches(1.65), Inches(2.6), Inches(0.3))
    set_text(tb.text_frame, role, font_size=12, bold=True, color=color, alignment=PP_ALIGN.CENTER, font_name="Calibri")
    
    # Description
    tb = add_text_box(slide, x + Inches(0.2), y + Inches(2.1), Inches(2.5), Inches(1.7))
    set_text(tb.text_frame, desc, font_size=11, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER, font_name="Calibri")

# Source note
tb = add_text_box(slide, Inches(0.8), Inches(6.8), Inches(11), Inches(0.35))
set_text(tb.text_frame, "Source: Belbin, R. M. (2010). Team Roles at Work (2nd ed.). Routledge.  |  https://www.belbin.com/about/belbin-team-roles", font_size=10, color=MID_GRAY, font_name="Calibri")

add_slide_number(slide, 7, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 8 — Tasks (Cooperative vs Collaborative)
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 2 — TASKS")
add_title(slide, "Team Tasks: Cooperative vs. Collaborative")

card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(5.6), Inches(4.5),
    "🤝  Collaborative Tasks (done together)", [
        "Brainstorming session: choosing the topic and target group",
        "Defining the website structure and key features",
        "Establishing team values and norms",
        "Final review, proofreading and quality assurance of all content",
        "Preparing and rehearsing this presentation",
    ], ACCENT2)

card_with_bullets(slide, Inches(6.8), Inches(2.2), Inches(5.6), Inches(4.5),
    "👤  Cooperative Tasks (divided individually)", [
        "[Name 1]: HTML/JS development — built the interactive checklist, timeline, accordion FAQ",
        "[Name 2]: CSS design — responsive layout, dark theme, animations, cards",
        "[Name 3]: Content research — registration, banking, healthcare, transport sections",
        "[Name 4]: Content research — food & shopping, social life, apps section; sourced images",
        "",
        "→  Replace names and tasks with your actual distribution",
    ], AMBER, bullet_size=12)

add_slide_number(slide, 8, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 9 — Section 3: Resources
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 3 — RESOURCES")
add_title(slide, "Resources Used")

card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "⏱️  Time", [
        "Project duration: ~6 weeks",
        "Team meetings: 2× per week, ~1.5 hours each",
        "Week 1–2: Ideation & research",
        "Week 3–4: Content creation",
        "Week 4–5: Web development",
        "Week 6: Testing, polish & presentation",
        "",
        "→ Adjust to your actual schedule",
    ], ACCENT, bullet_size=12)

card_with_bullets(slide, Inches(4.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "🛠️  Material / Technology", [
        "ICaP module materials (team roles, conflict resolution models)",
        "HTML5, CSS3, JavaScript",
        "VS Code (code editor)",
        "Git / GitHub (version control)",
        "Google Docs (shared writing)",
        "Official data sources: OvGU, Studentenwerk, MVB, City of Magdeburg",
    ], AMBER, bullet_size=12)

card_with_bullets(slide, Inches(8.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "👥  Persons", [
        "ICaP facilitators — guidance on teamwork and intercultural skills",
        "Teacher feedback session insights",
        "[Mentor / buddy name, if applicable]",
        "[Expert or senior student interviewed, if any]",
        "",
        "→ Fill in actual names",
    ], ROSE, bullet_size=12)

add_slide_number(slide, 9, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 10 — Section 4: Implementation & Sustainability
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 4 — IMPLEMENTATION & SUSTAINABILITY")
add_title(slide, "Implementation & Sustainable Use")

card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "🚀  Distribution", [
        "Host for free on GitHub Pages or Vercel",
        "Share link + QR code with:",
        "  – OvGU International Office",
        "  – ESN Magdeburg",
        "  – International student WhatsApp & Facebook groups",
        "  – University orientation materials",
    ], ACCENT2, bullet_size=12)

card_with_bullets(slide, Inches(4.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "📊  Monitoring", [
        "Track website visits via Google Analytics or Plausible",
        "Monitor most/least visited sections",
        "Embedded feedback form at the bottom of the page",
        "Survey after first month: \"Did this guide help you?\"",
        "Track checklist completion rates",
    ], AMBER, bullet_size=12)

card_with_bullets(slide, Inches(8.8), Inches(2.2), Inches(3.7), Inches(4.5),
    "🛎️  Customer Service", [
        "Contact email for questions / corrections",
        "Bi-annual content review (before WiSe and SoSe)",
        "Update prices, regulations, and links each semester",
        "Community contributions via GitHub pull requests",
        "Possible handoff to student council or International Office",
    ], CYAN, bullet_size=12)

add_slide_number(slide, 10, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 11 — Section 5: Teamwork Reflection (What went well)
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 5 — TEAMWORK REFLECTION")
add_title(slide, "Teamwork Process: Reflection")
add_subtitle_text(slide, "Including insights from the Teacher Feedback Session")

card_with_bullets(slide, Inches(0.8), Inches(2.3), Inches(5.6), Inches(2.0),
    "✅  What Went Well", [
        "[Example: Effective communication via WhatsApp — quick responses and clear updates]",
        "[Example: Respected internal deadlines; no major delays]",
        "[Example: Diverse cultural perspectives enriched our content quality]",
    ], ACCENT2)

card_with_bullets(slide, Inches(6.8), Inches(2.3), Inches(5.6), Inches(2.0),
    "📝  Teacher Feedback Insights", [
        "[Insert specific feedback from your teacher feedback session]",
        "[How did you apply this feedback to improve your teamwork?]",
    ], ACCENT)

card_with_bullets(slide, Inches(0.8), Inches(4.6), Inches(11.6), Inches(2.8),
    "⚡  Complicated Situations (2 examples)", [
        "Situation 1: [e.g., Disagreement on design — one member preferred minimalist, another wanted colourful]",
        "  → Explanation: [Cultural difference in aesthetic preferences / different design backgrounds]",
        "  → Tool used: [e.g., Team voting + compromise; referred to our norm of \"feedback on ideas, not people\"]",
        "  → Effect: [e.g., Found a middle ground with dark theme + colourful accent cards]",
        "",
        "Situation 2: [e.g., Unequal workload — one member had exam conflicts during Week 4]",
        "  → Explanation: [Different academic schedules, not cultural — but miscommunication about availability]",
        "  → Tool used: [e.g., Active listening, re-negotiation of task distribution using DESC feedback model]",
        "  → Effect: [e.g., Redistributed tasks and adjusted timeline; reduced frustration]",
    ], AMBER, bullet_size=11)

add_slide_number(slide, 11, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 12 — Improvements
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 5 — IMPROVEMENTS")
add_title(slide, "What Would We Improve?")

card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(5.6), Inches(3.5),
    "🔄  Improvement 1", [
        "[Example: Set earlier internal deadlines — submitting the day before the real deadline caused unnecessary stress]",
        "",
        "What we would do differently:",
        "→ Internal deadline = 3 days before actual deadline",
        "→ Build in a buffer for unexpected issues",
    ], ROSE)

card_with_bullets(slide, Inches(6.8), Inches(2.2), Inches(5.6), Inches(3.5),
    "🔄  Improvement 2", [
        "[Example: Use a structured project management tool (Trello/Notion) instead of only WhatsApp chat]",
        "",
        "What we would do differently:",
        "→ Create a shared Kanban board from Day 1",
        "→ Assign tasks with clear owners and due dates",
    ], CYAN)

# Note
tb = add_text_box(slide, Inches(0.8), Inches(6.2), Inches(11.6), Inches(0.4))
set_text(tb.text_frame, "⚠️  Replace examples with your actual experiences.", font_size=12, color=AMBER, font_name="Calibri")

add_slide_number(slide, 12, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 13 — Section 6: Competence Development & Lessons Learned
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

add_section_tag(slide, "SECTION 6 — COMPETENCE & LESSONS LEARNED")
add_title(slide, "Competence Development & Lessons Learned")

# Individual competence cards
card_with_bullets(slide, Inches(0.8), Inches(2.2), Inches(5.6), Inches(2.2),
    "🌍  Intercultural Competence Growth (per person)", [
        "[Name 1]: [e.g., Learned to adapt my direct communication style for more harmony-oriented teammates]",
        "[Name 2]: [e.g., Improved patience and active listening when discussing unfamiliar topics]",
        "[Name 3]: [e.g., Became more comfortable expressing disagreement respectfully]",
        "[Name 4]: [e.g., Learned how to navigate different cultural approaches to punctuality]",
    ], ACCENT2, bullet_size=12)

card_with_bullets(slide, Inches(6.8), Inches(2.2), Inches(5.6), Inches(2.2),
    "💡  Biggest Lessons — Intercultural Team", [
        "[e.g., Never assume something is 'obvious' — always clarify expectations explicitly]",
        "[e.g., Diverse perspectives make a product more comprehensive and inclusive]",
    ], ACCENT)

card_with_bullets(slide, Inches(0.8), Inches(4.7), Inches(11.6), Inches(2.2),
    "🚀  Biggest Lessons — Product Development", [
        "[e.g., Content research takes 3× longer than expected — accurate data requires verifying multiple official sources]",
        "[e.g., Mobile-first design is essential — our target group uses smartphones more than laptops]",
        "[e.g., User testing early reveals blind spots — what's obvious to us isn't obvious to a newcomer]",
    ], AMBER)

add_slide_number(slide, 13, TOTAL_SLIDES)


# ════════════════════════════════════════════════════════════════════
# SLIDE 14 — Thank You + References
# ════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
set_slide_bg(slide, BG_DARK)

# Decorative circle
circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.5), Inches(4.5), Inches(5), Inches(5))
circ.fill.solid()
circ.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x4A)
circ.line.fill.background()

circ2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.5), Inches(0.8), Inches(1.5), Inches(1.5))
circ2.fill.solid()
circ2.fill.fore_color.rgb = ACCENT
circ2.line.fill.background()

# Main content
tb = add_text_box(slide, Inches(1.2), Inches(1.0), Inches(8), Inches(1.0))
set_text(tb.text_frame, "Thank You!", font_size=48, bold=True, color=WHITE, font_name="Calibri")

tb = add_text_box(slide, Inches(1.2), Inches(2.0), Inches(7), Inches(0.6))
set_text(tb.text_frame, "We look forward to your questions.", font_size=18, color=LIGHT_GRAY, font_name="Calibri")

# Product link
tb = add_text_box(slide, Inches(1.2), Inches(2.8), Inches(7), Inches(0.4))
tf = tb.text_frame
set_text(tf, "🔗  Product Link: [Insert URL here]", font_size=14, bold=True, color=ACCENT2, font_name="Calibri")

# References section
tb = add_text_box(slide, Inches(1.2), Inches(3.6), Inches(5), Inches(0.4))
set_text(tb.text_frame, "References (APA 7th Edition)", font_size=16, bold=True, color=AMBER, font_name="Calibri")

refs = [
    "Belbin, R. M. (2010). Team Roles at Work (2nd ed.). Routledge.",
    "Landeshauptstadt Magdeburg. (2026). Anmeldung einer Wohnung. https://www.magdeburg.de",
    "Magdeburger Verkehrsbetriebe. (2026). Tickets und Tarife. https://www.mvbnet.de",
    "Otto-von-Guericke-Universität Magdeburg. (2026). International Students. https://www.ovgu.de",
    "Studentenwerk Magdeburg. (2026). Wohnen. https://www.studentenwerk-magdeburg.de",
    "[Add any additional sources you used — ICaP module materials, textbooks, etc.]",
]

tb = add_text_box(slide, Inches(1.2), Inches(4.1), Inches(9), Inches(3.0))
tf = tb.text_frame
tf.word_wrap = True
first = True
for ref in refs:
    if first:
        set_text(tf, ref, font_size=10, color=LIGHT_GRAY, font_name="Calibri")
        first = False
    else:
        add_bullet(tf, ref, font_size=10, color=LIGHT_GRAY, font_name="Calibri")

add_slide_number(slide, 14, TOTAL_SLIDES)


# ── Save ────────────────────────────────────────────────────────────
output_path = os.path.join(os.path.dirname(__file__), "ICaP_Presentation.pptx")
prs.save(output_path)
print(f"Presentation saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
