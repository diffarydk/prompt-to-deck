# -*- coding: utf-8 -*-
"""
Builds the base deck for "Discover Telkom University & Computer Engineering".

Output: output/telkom_university_computer_engineering_base.pptx
No animations, no transitions. Animation is applied afterwards by
animation-engine/engine.py from workspace/animation_spec.json.

Follows workspace/design_spec.md.
"""

import os

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.ns import qn

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "workspace", "final_assets")
LOGO = os.path.join(ROOT, "workspace", "assets", "telu_logo.png")
OUT = os.path.join(ROOT, "output", "telkom_university_computer_engineering_base.pptx")

# ---------------------------------------------------------------- palette
INK = "0A1322"
PANEL = "14233A"
NODE = "1E2F4A"
HAIR = "2A3B55"
PAPER = "F5F7FA"
WHITE = "FFFFFF"
HAIR_LIGHT = "D8DEE8"
RED = "ED3136"
BLUE = "0075BE"
MUTED = "9FB0C6"
MUTED_DARK = "5A6B82"
BODY_LIGHT = "33475F"
FOOT_LIGHT = "9AA6B8"

LIGHT = "Segoe UI Light"
SEMI = "Segoe UI Semibold"
REG = "Segoe UI"

# ---------------------------------------------------------------- primitives


def _strip_style(shape):
    """Remove the theme style reference (kills inherited shadow / line / fill)."""
    el = shape._element
    st = el.find(qn("p:style"))
    if st is not None:
        el.remove(st)


def add_rect(container, name, x, y, w, h, fill=None, line=None, line_w=1.0,
             shape=MSO_SHAPE.RECTANGLE):
    sp = container.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    _strip_style(sp)
    sp.shadow.inherit = False
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = RGBColor.from_string(line)
        sp.line.width = Pt(line_w)
    sp.name = name
    return sp


def add_conn(container, name, x1, y1, x2, y2, color, width_pt):
    c = container.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    _strip_style(c)
    c.shadow.inherit = False
    c.line.color.rgb = RGBColor.from_string(color)
    c.line.width = Pt(width_pt)
    c.name = name
    return c


def add_pic(container, name, path, x, y, w, h, crop=None):
    pic = container.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    if crop is not None:
        cl, cr, ct, cb = crop
        pic.crop_left = cl
        pic.crop_right = cr
        pic.crop_top = ct
        pic.crop_bottom = cb
    return pic


def R(t, font, size, color, spc=None):
    return {"t": t, "font": font, "size": size, "color": color, "spc": spc}


def P(*runs, align=None, ls=None, sb=0, sa=0):
    return {"runs": list(runs), "align": align, "ls": ls, "sb": sb, "sa": sa}


def write_paras(tf, paras, default_align=PP_ALIGN.LEFT):
    first = True
    for spec in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = spec["align"] if spec["align"] is not None else default_align
        if spec["ls"] is not None:
            p.line_spacing = spec["ls"]
        p.space_before = Pt(spec["sb"])
        p.space_after = Pt(spec["sa"])
        for rd in spec["runs"]:
            r = p.add_run()
            r.text = rd["t"]
            f = r.font
            f.name = rd["font"]
            f.size = Pt(rd["size"])
            f.bold = False
            f.italic = False
            f.color.rgb = RGBColor.from_string(rd["color"])
            if rd["spc"] is not None:
                r._r.get_or_add_rPr().set("spc", str(int(rd["spc"])))


def prep_tf(tf, anchor, margins):
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    tf.vertical_anchor = anchor


def add_text(container, name, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP,
             align=PP_ALIGN.LEFT, margins=(0, 0, 0, 0)):
    tb = container.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    prep_tf(tb.text_frame, anchor, margins)
    write_paras(tb.text_frame, paras, align)
    return tb


def set_shape_text(shape, paras, anchor, margins, align):
    prep_tf(shape.text_frame, anchor, margins)
    write_paras(shape.text_frame, paras, align)


def add_group(slide, name):
    g = slide.shapes.add_group_shape()
    g.name = name
    return g


# ---------------------------------------------------------------- deck

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

S1_HERO = os.path.join(ASSETS, "s1_hero.jpg")
S2_PENDOPO = os.path.join(ASSETS, "s2_pendopo.jpg")
S2_MAIN = os.path.join(ASSETS, "s2_main.jpg")
S3_PHOTO = os.path.join(ASSETS, "s3_fte_building.jpg")
S5_CCTV = os.path.join(ASSETS, "s5_cctv.jpg")
S5_IOT = os.path.join(ASSETS, "s5_iot.jpg")
S5_RFID = os.path.join(ASSETS, "s5_rfid.jpg")

# ======================================================================
# SLIDE 1 — Discover Telkom University
# ======================================================================
s1 = prs.slides.add_slide(BLANK)

add_rect(s1, "S01_BG", 0, 0, 13.333, 7.5, fill=INK)
add_pic(s1, "!!MORPH_HERO", S1_HERO, 0, 0, 13.333, 3.90)

add_rect(s1, "S01_LOGOCHIP", 11.20, 0.42, 1.60, 0.56, fill=WHITE)
# logo kept at its true 2.692 aspect ratio (width 1.24 -> height 0.46), centred in the chip
add_pic(s1, "S01_LOGO", LOGO, 11.38, 0.47, 1.24, 0.46)

add_text(
    s1, "!!MORPH_EYEBROW", 0.85, 0.55, 7.0, 0.32,
    [P(R("TELKOM UNIVERSITY · BANDUNG, INDONESIA", SEMI, 11, WHITE, 200))],
)

g = add_group(s1, "S01_RULE")
add_rect(g, "S01_RULE_DOT", 0.85, 4.06, 0.12, 0.12, fill=RED, shape=MSO_SHAPE.OVAL)
add_conn(g, "S01_RULE_LINE", 1.02, 4.12, 2.20, 4.12, HAIR, 1.0)

add_text(
    s1, "S01_TITLE", 0.85, 4.30, 7.60, 1.85,
    [
        P(R("Discover", LIGHT, 54, WHITE), ls=0.95, sb=0),
        P(R("Telkom University", SEMI, 54, WHITE), ls=0.95, sb=0),
    ],
)

add_text(
    s1, "S01_SUB", 0.85, 6.28, 6.90, 0.80,
    [P(R(
        "A place to learn, grow, and create the future — a research and entrepreneurial "
        "university in the heart of Bandung.", REG, 14, MUTED), ls=1.35)],
)

g = add_group(s1, "S01_STATS")
stats = [
    ("2013", "ESTABLISHED IN BANDUNG"),
    ("41,687", "ACTIVE STUDENTS"),
    ("87", "STUDY PROGRAMS · 8 FACULTIES"),
]
for i, (num, lab) in enumerate(stats):
    t = 4.30 + i * 0.85
    if i > 0:
        add_conn(g, "S01_STATS_HAIR%d" % i, 9.05, t, 12.50, t, HAIR, 1.0)
    add_text(g, "S01_STATS_NUM%d" % (i + 1), 9.05, t, 3.45, 0.50,
             [P(R(num, LIGHT, 30, WHITE))])
    add_text(g, "S01_STATS_LAB%d" % (i + 1), 9.05, t + 0.52, 3.45, 0.18,
             [P(R(lab, SEMI, 9.5, MUTED, 150))])

add_text(
    s1, "S01_FOOT", 0.85, 7.05, 6.0, 0.25,
    [P(R("UNDERGRADUATE ADMISSION BRIEFING", SEMI, 9, MUTED_DARK, 200))],
)

s1.notes_slide.notes_text_frame.text = (
    "Telkom University, Bandung; opened in 2013 through the merger of Politeknik Telkom, "
    "Institut Teknologi Telkom and Institut Manajemen Telkom (Kepmen 270/E/O/2013). "
    "Vision: National Excellence Entrepreneurial University based on SAFE AI by 2028. "
    'Motto: "Creating the Future". '
    "Figures from telkomuniversity.ac.id/fakta-dan-angka (41,687 active students, "
    "8 faculties, 87 study programs). Photo: telkomuniversity.ac.id."
)

# ======================================================================
# SLIDE 2 — Campus, Innovation & Future
# ======================================================================
s2 = prs.slides.add_slide(BLANK)

add_rect(s2, "S02_BG", 0, 0, 13.333, 7.5, fill=INK)
add_text(
    s2, "!!MORPH_EYEBROW", 0.85, 0.55, 7.0, 0.32,
    [P(R("02 — CAMPUS, INNOVATION & FUTURE", SEMI, 11, WHITE, 200))],
)
# crop left/right so the visible source area matches the 6.35 x 4.55 frame (1.396)
add_pic(s2, "!!MORPH_HERO", S2_PENDOPO, 0.85, 1.45, 6.35, 4.55,
        crop=(0.18238, 0.18238, 0.0, 0.0))
# crop top/bottom 1.37 % to fill the 2.55 x 1.55 frame
add_pic(s2, "S02_SMALLIMG", S2_MAIN, 4.85, 4.85, 2.55, 1.55,
        crop=(0.0, 0.0, 0.01372, 0.01372))
# caption box kept left of the overlapping inset image (width 3.85 instead of 6.35)
add_text(
    s2, "S02_CAPTION", 0.85, 6.18, 3.85, 0.45,
    [P(R("Campus green space and social areas — one of the social spaces spread across "
         "the campus.", REG, 10, MUTED), ls=1.2)],
)

add_text(
    s2, "S02_HEADLINE", 7.75, 1.40, 4.75, 1.65,
    [P(R("A campus built for building things.", LIGHT, 32, WHITE), ls=1.0)],
)
add_text(
    s2, "S02_BODY", 7.75, 3.20, 4.75, 0.85,
    [P(R("A 55-hectare campus in Bandung where classrooms, research labs and student "
         "life sit inside one walkable ecosystem.", REG, 12.5, MUTED), ls=1.35)],
)

g = add_group(s2, "S02_FACETS")
facets = [
    ("LEARN", "Open Library · 129,575 titles"),
    ("BUILD", "36 Centers of Excellence · 3 PUI-PT · Bandung Techno Park"),
    ("LIVE", "18 dormitory buildings · electric campus shuttle"),
]
for i, (label, detail) in enumerate(facets):
    t = 4.20 + i * 0.70
    if i > 0:
        add_conn(g, "S02_FACETS_HAIR%d" % i, 7.75, t, 12.50, t, HAIR, 1.0)
    add_rect(g, "S02_FACETS_DOT%d" % (i + 1), 7.75, t + 0.15, 0.10, 0.10,
             fill=RED, shape=MSO_SHAPE.OVAL)
    add_text(g, "S02_FACETS_LAB%d" % (i + 1), 7.95, t + 0.10, 4.55, 0.18,
             [P(R(label, SEMI, 10, WHITE, 150))])
    add_text(g, "S02_FACETS_DET%d" % (i + 1), 7.95, t + 0.31, 4.55, 0.24,
             [P(R(detail, REG, 11, MUTED))])

add_text(
    s2, "S02_FOOT", 0.85, 7.05, 8.0, 0.25,
    [P(R("TELKOM UNIVERSITY · BANDUNG", SEMI, 9, MUTED_DARK, 200))],
)

s2.notes_slide.notes_text_frame.text = (
    "Campus area 55 Ha (telkomuniversity.ac.id/tentang). Open Library 129,575 titles "
    "(telkomuniversity.ac.id/fasilitas-kampus). 36 Centers of Excellence, 3 PUI-PT, "
    "20 expert groups (telkomuniversity.ac.id/fakta-dan-angka). Bandung Techno Park. "
    "18 dormitory buildings. TUC electric campus vehicles. "
    "Photos: telkomuniversity.ac.id/fasilitas-kampus."
)

# ======================================================================
# SLIDE 3 — Faculty of Electrical Engineering
# ======================================================================
s3 = prs.slides.add_slide(BLANK)

add_rect(s3, "S03_BG", 0, 0, 13.333, 7.5, fill=PAPER)
add_text(
    s3, "S03_EYEBROW", 0.85, 0.55, 7.0, 0.32,
    [P(R("03 — FACULTY OF ELECTRICAL ENGINEERING (FTE)", SEMI, 11, MUTED_DARK, 200))],
)
add_text(
    s3, "S03_HEADLINE", 0.85, 1.25, 5.00, 1.85,
    [P(R("The largest and oldest faculty at Telkom University.", LIGHT, 32, INK), ls=1.0)],
)
add_text(
    s3, "S03_BODY", 0.85, 3.25, 4.85, 1.35,
    [P(R("FTE develops education, research and entrepreneurship in electrical and physics "
         "engineering, built on information technology — aiming for an internationally "
         "standard faculty.", REG, 12.5, BODY_LIGHT), ls=1.35)],
)
add_pic(s3, "S03_PHOTO", S3_PHOTO, 0.85, 4.85, 4.85, 2.10,
        crop=(0.0, 0.0, 0.10, 0.18))

g = add_group(s3, "S03_MAP")
add_rect(g, "S03_MAP_BOX", 6.35, 1.20, 6.15, 5.05, fill=WHITE, line=HAIR_LIGHT, line_w=1.0)
add_text(g, "S03_MAP_HEADER", 6.65, 1.48, 5.55, 0.22,
         [P(R("STUDY PROGRAMS", SEMI, 10, MUTED_DARK, 200))])
add_text(g, "S03_MAP_SUB1", 6.65, 1.80, 5.55, 0.20,
         [P(R("BACHELOR (S1)", SEMI, 9.5, BLUE, 150))])

s1_chips = [
    (6.65, 2.10, "S1 Electrical Engineering"),
    (9.55, 2.10, "S1 Telecommunication Engineering"),
    (6.65, 2.85, "S1 Engineering Physics"),
    (6.65, 3.60, "S1 Biomedical Engineering"),
    (9.55, 3.60, "S1 Energy Systems Engineering"),
]
for i, (x, y, label) in enumerate(s1_chips):
    chip = add_rect(g, "S03_MAP_CHIP%d" % (i + 1), x, y, 2.70, 0.62,
                    fill=PAPER, line=HAIR_LIGHT, line_w=1.0)
    set_shape_text(chip, [P(R(label, REG, 11, INK))], MSO_ANCHOR.MIDDLE,
                   (0.14, 0.06, 0.0, 0.0), PP_ALIGN.LEFT)

add_conn(g, "S03_MAP_DIVIDER", 6.65, 4.45, 12.20, 4.45, HAIR_LIGHT, 1.0)
add_text(g, "S03_MAP_SUB2", 6.65, 4.60, 5.55, 0.20,
         [P(R("MASTER (S2) & DOCTORAL (S3)", SEMI, 9.5, BLUE, 150))])

s2_chips = [
    (6.65, 4.92, "S2 Electrical Engineering"),
    (9.55, 4.92, "S3 Electrical Engineering"),
]
for i, (x, y, label) in enumerate(s2_chips):
    chip = add_rect(g, "S03_MAP_CHIP%d" % (i + 6), x, y, 2.70, 0.62,
                    fill=PAPER, line=HAIR_LIGHT, line_w=1.0)
    set_shape_text(chip, [P(R(label, REG, 11, INK))], MSO_ANCHOR.MIDDLE,
                   (0.14, 0.06, 0.0, 0.0), PP_ALIGN.LEFT)

add_text(g, "S03_MAP_NOTE", 6.65, 5.72, 5.55, 0.20,
         [P(R("Four study programs hold IABEE international accreditation.",
              REG, 10, MUTED_DARK))])

# top-level morph subject — the S1 Computer Engineering program chip
prodi = add_rect(s3, "!!MORPH_PRODI", 9.55, 2.85, 2.70, 0.62, fill=RED)
set_shape_text(prodi, [P(R("S1 Computer Engineering", SEMI, 11, WHITE))],
               MSO_ANCHOR.MIDDLE, (0.14, 0.06, 0.0, 0.0), PP_ALIGN.LEFT)

add_text(
    s3, "S03_CAPTION", 6.35, 6.45, 6.15, 0.50,
    [P(R("From Bachelor's to Doctoral — including programs at the Jakarta and Surabaya "
         "campuses.", REG, 10.5, MUTED_DARK), ls=1.2)],
)
add_text(
    s3, "S03_FOOT", 0.85, 7.05, 8.0, 0.25,
    [P(R("TELKOM UNIVERSITY · FACULTY OF ELECTRICAL ENGINEERING", SEMI, 9, FOOT_LIGHT, 200))],
)

s3.notes_slide.notes_text_frame.text = (
    "FTE is the largest and oldest faculty; vision and mission from "
    "telkomuniversity.ac.id/fakultas-teknik-elektro. Program list from the same page; "
    "IABEE-accredited programs per telkomuniversity.ac.id/en/school-of-electrical-engineering. "
    "Photo: same page."
)

# ======================================================================
# SLIDE 4 — Discover Computer Engineering
# ======================================================================
s4 = prs.slides.add_slide(BLANK)

add_rect(s4, "S04_BG", 0, 0, 13.333, 7.5, fill=INK)
add_text(
    s4, "S04_EYEBROW", 0.85, 0.55, 8.0, 0.32,
    [P(R("04 — S1 COMPUTER ENGINEERING · BACHELOR OF ENGINEERING (S.T.)",
         SEMI, 11, MUTED, 200))],
)
add_text(
    s4, "S04_HEADLINE", 0.85, 1.20, 5.20, 1.80,
    [P(R("Where hardware and software become one system.", LIGHT, 32, WHITE), ls=1.0)],
)
add_text(
    s4, "S04_BODY", 0.85, 3.15, 5.00, 1.30,
    [P(R("Graduates are prepared to design, develop, integrate and manage modern computing "
         "systems — competent in hardware, software and computer system architecture.",
         REG, 12.5, MUTED), ls=1.35)],
)

g = add_group(s4, "S04_BADGES")
badges = [
    ('BAN-PT "Unggul"', "National accreditation, study program level"),
    ("IABEE", "General Accredited, 2025"),
]
for i, (title, detail) in enumerate(badges):
    t = 4.70 + i * 0.725
    add_rect(g, "S04_BADGES_DOT%d" % (i + 1), 0.85, t + 0.06, 0.10, 0.10,
             fill=RED, shape=MSO_SHAPE.OVAL)
    add_text(g, "S04_BADGES_TITLE%d" % (i + 1), 1.05, t, 4.80, 0.22,
             [P(R(title, SEMI, 11, WHITE))])
    add_text(g, "S04_BADGES_DET%d" % (i + 1), 1.05, t + 0.22, 4.80, 0.22,
             [P(R(detail, REG, 10.5, MUTED))])

add_text(
    s4, "S04_LABS", 0.85, 6.35, 5.20, 0.55,
    [P(R("Research laboratories — EvConn · i-SMILE · RnEST · Seculab · SEA",
         REG, 10.5, MUTED))],
)
add_text(
    s4, "S04_FOOT", 0.85, 7.05, 8.0, 0.25,
    [P(R("TELKOM UNIVERSITY · S1 COMPUTER ENGINEERING", SEMI, 9, MUTED_DARK, 200))],
)

# connectors (behind nodes)
add_conn(s4, "S04_LINK_HW", 7.725, 3.00, 8.45, 3.75, HAIR, 1.25)
add_conn(s4, "S04_LINK_SW", 11.325, 3.00, 10.95, 3.75, HAIR, 1.25)
add_conn(s4, "S04_LINK_NET", 9.70, 4.55, 9.70, 5.60, HAIR, 1.25)

node = add_rect(s4, "S04_NODE_HW", 6.45, 1.50, 2.55, 1.50, fill=PANEL, line=HAIR, line_w=1.0)
set_shape_text(
    node,
    [
        P(R("HARDWARE", SEMI, 11, WHITE, 150)),
        P(R("Microprocessors · Sensors · Embedded systems", REG, 10, MUTED), sb=5),
    ],
    MSO_ANCHOR.MIDDLE, (0.18, 0.14, 0.08, 0.08), PP_ALIGN.LEFT,
)

node = add_rect(s4, "S04_NODE_SW", 10.05, 1.50, 2.55, 1.50, fill=PANEL, line=HAIR, line_w=1.0)
set_shape_text(
    node,
    [
        P(R("SOFTWARE", SEMI, 11, WHITE, 150)),
        P(R("Algorithms · Applications · Artificial intelligence", REG, 10, MUTED), sb=5),
    ],
    MSO_ANCHOR.MIDDLE, (0.18, 0.14, 0.08, 0.08), PP_ALIGN.LEFT,
)

node = add_rect(s4, "S04_NODE_NET", 8.25, 5.60, 2.90, 1.20, fill=PANEL, line=HAIR, line_w=1.0)
set_shape_text(
    node,
    [
        P(R("NETWORK & IoT", SEMI, 11, WHITE, 150)),
        P(R("Computer networks · IoT · Cloud", REG, 10, MUTED), sb=5),
    ],
    MSO_ANCHOR.MIDDLE, (0.18, 0.14, 0.08, 0.08), PP_ALIGN.LEFT,
)

prodi = add_rect(s4, "!!MORPH_PRODI", 8.45, 3.50, 2.50, 1.05, fill=RED)
set_shape_text(prodi, [P(R("S1 Computer Engineering", SEMI, 11, WHITE))],
               MSO_ANCHOR.MIDDLE, (0.06, 0.06, 0.0, 0.0), PP_ALIGN.CENTER)

add_rect(s4, "S04_SIGNAL", 7.615, 2.890, 0.22, 0.22, fill=RED, shape=MSO_SHAPE.OVAL)

s4.notes_slide.notes_text_frame.text = (
    "Graduate profile and accreditation from "
    "bce.telkomuniversity.ac.id/profil-prodi/profil-lulusan and "
    "bce.telkomuniversity.ac.id/profil-prodi/sejarah-singkat (BAN-PT \"Unggul\" SK "
    "13474/SK/BAN-PT/Akred/S/XII/2021; IABEE General Accredited 2025). "
    "Research laboratories from bce.telkomuniversity.ac.id/lab-riset."
)

# ======================================================================
# SLIDE 5 — Build the Future with Computer Engineering
# ======================================================================
s5 = prs.slides.add_slide(BLANK)

add_rect(s5, "S05_BG", 0, 0, 13.333, 7.5, fill=INK)
add_text(
    s5, "S05_EYEBROW", 0.85, 0.55, 7.0, 0.32,
    [P(R("05 — BUILD THE FUTURE", SEMI, 11, MUTED, 200))],
)
add_text(
    s5, "S05_HEADLINE", 0.85, 1.10, 7.60, 1.25,
    [P(R("Build the future with Computer Engineering.", LIGHT, 34, WHITE), ls=1.0)],
)

g = add_group(s5, "S05_APPS")
apps = [
    ("A", 0.85, 2.70, S5_CCTV, 0.03977, "AI-powered CCTV installed for a smart mosque security system"),
    ("B", 3.75, 1.95, S5_IOT, 0.16761, "IoT-based automatic sieve filter for aquaculture"),
    ("C", 5.90, 2.35, S5_RFID, 0.10030, "RFID-integrated digital library system for a school"),
]
for tag, x, w, path, crop, caption in apps:
    add_pic(g, "S05_APP_%s" % tag, path, x, 2.65, w, 2.20,
            crop=(crop, crop, 0.0, 0.0))
    add_text(g, "S05_APP_CAP_%s" % tag, x, 4.95, w, 0.45,
             [P(R(caption, REG, 10, MUTED), ls=1.2)])
add_text(
    g, "S05_APPS_NOTE", 0.85, 5.55, 7.45, 0.20,
    [P(R("COMMUNITY SERVICE PROJECTS BY S1 COMPUTER ENGINEERING, 2026",
         SEMI, 9.5, MUTED_DARK, 150))],
)

add_conn(s5, "S05_RULE", 0.85, 6.55, 8.25, 6.55, HAIR, 1.0)
add_rect(s5, "S05_SIGNAL", 0.850, 6.440, 0.22, 0.22, fill=RED, shape=MSO_SHAPE.OVAL)

g = add_group(s5, "S05_CAREERS")
add_text(g, "S05_CAREERS_HEADER", 8.80, 1.10, 3.70, 0.20,
         [P(R("WHERE GRADUATES GO", SEMI, 10, MUTED, 200))])
add_conn(g, "S05_CAREERS_HAIR0", 8.80, 1.40, 12.50, 1.40, HAIR, 1.0)
careers = [
    ("Computer engineering professionals", "Innovative solutions to engineering problems"),
    ("Researchers & further study", "Lifelong learners who adapt to technology"),
    ("Technopreneurs in computing", "Building ventures around their own innovations"),
]
for i, (title, detail) in enumerate(careers):
    t = 1.40 + i * 1.05
    if i > 0:
        add_conn(g, "S05_CAREERS_HAIR%d" % i, 8.80, t, 12.50, t, HAIR, 1.0)
    add_rect(g, "S05_CAREERS_DOT%d" % (i + 1), 8.80, t + 0.21, 0.10, 0.10,
             fill=RED, shape=MSO_SHAPE.OVAL)
    add_text(g, "S05_CAREERS_TITLE%d" % (i + 1), 9.00, t + 0.14, 3.50, 0.26,
             [P(R(title, SEMI, 12, WHITE))])
    add_text(g, "S05_CAREERS_DET%d" % (i + 1), 9.00, t + 0.41, 3.50, 0.24,
             [P(R(detail, REG, 10.5, MUTED))])

g = add_group(s5, "S05_CTA")
add_text(g, "S05_CTA_TITLE", 8.80, 4.85, 3.70, 0.34,
         [P(R("Your future starts here.", SEMI, 20, WHITE))])
add_text(g, "S05_CTA_SUB", 8.80, 5.23, 3.70, 0.22,
         [P(R("Apply through the undergraduate admission portal", REG, 11, MUTED))])
cta_btn = add_rect(g, "S05_CTA_BUTTON", 8.80, 5.60, 3.70, 0.52, fill=RED)
set_shape_text(cta_btn, [P(R("smb.telkomuniversity.ac.id", SEMI, 11.5, WHITE))],
               MSO_ANCHOR.MIDDLE, (0.05, 0.05, 0.0, 0.0), PP_ALIGN.CENTER)
add_text(g, "S05_CTA_URL", 8.80, 6.22, 3.70, 0.22,
         [P(R("bce.telkomuniversity.ac.id", REG, 10.5, MUTED))])

add_text(
    s5, "S05_FOOT", 0.85, 7.05, 8.5, 0.25,
    [P(R("COMPUTER ENGINEERING · FACULTY OF ELECTRICAL ENGINEERING · TELKOM UNIVERSITY",
         SEMI, 9, MUTED_DARK, 200))],
)

s5.notes_slide.notes_text_frame.text = (
    "Projects from bce.telkomuniversity.ac.id news (2026): AI CCTV at Masjid Al-Quddus; "
    "IoT sieve filter at Pondok Pesantren Al Aziz; RFID digital library at Sekolah Binekas. "
    "Career paths from bce.telkomuniversity.ac.id/profil-prodi/profil-lulusan."
)

# ---------------------------------------------------------------- properties

prs.core_properties.title = "Discover Telkom University & Computer Engineering"
prs.core_properties.author = "Telkom University"
prs.core_properties.subject = "Undergraduate admission briefing"

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)

print("Saved:", OUT, os.path.getsize(OUT), "bytes")

# ---------------------------------------------------------------- sanity dump
chk = Presentation(OUT)
print("Slides:", len(chk.slides), "size:", chk.slide_width, chk.slide_height)


def dump(shapes, indent=0):
    for sh in shapes:
        print("  " * indent + "%-24s %-22s L=%7.3f T=%7.3f W=%7.3f H=%7.3f" % (
            sh.name, str(sh.shape_type),
            sh.left / 914400 if sh.left is not None else -1,
            sh.top / 914400 if sh.top is not None else -1,
            sh.width / 914400 if sh.width is not None else -1,
            sh.height / 914400 if sh.height is not None else -1,
        ))
        if sh.shape_type == 6:
            dump(sh.shapes, indent + 1)


for i, sl in enumerate(chk.slides, 1):
    print("--- slide", i)
    dump(sl.shapes)
