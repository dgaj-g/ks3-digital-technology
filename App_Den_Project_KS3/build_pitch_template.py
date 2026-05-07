"""Generate AppDen_Pitch_Template.pptx — 12 pre-laid-out slides matching the project brief."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from copy import deepcopy

# ---------- Brand palette (placeholder colours — students replace) ----------
DEEP_PURPLE = RGBColor(0x30, 0x2B, 0x63)
NAVY = RGBColor(0x0F, 0x0C, 0x29)
GOLD = RGBColor(0xFF, 0xD7, 0x00)
ORANGE = RGBColor(0xFF, 0x8C, 0x42)
LIGHT_BG = RGBColor(0xF8, 0xF8, 0xFC)
DIVIDER = RGBColor(0xE0, 0xE0, 0xEA)
TEXT_DARK = RGBColor(0x22, 0x22, 0x33)
TEXT_MUTED = RGBColor(0x88, 0x88, 0x99)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

import os as _os
LOGO_PATH = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'school-logo.png')
SCHOOL_NAME = "St Mary's Grammar School, Magherafelt"


def add_school_badge(slide, x_in, y_in, logo_h_in=0.7, on_dark=True):
    """Place school crest + school name in the top-right corner."""
    slide.shapes.add_picture(LOGO_PATH, Inches(x_in), Inches(y_in), height=Inches(logo_h_in))
    txt_colour = GOLD if on_dark else DEEP_PURPLE
    add_text(slide, Inches(x_in - 4.5), Inches(y_in + 0.2), Inches(4.4), Inches(0.4),
             SCHOOL_NAME, size=11, bold=True, colour=txt_colour, align=PP_ALIGN.RIGHT)


def add_background(slide, colour=LIGHT_BG):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    bg.fill.solid()
    bg.fill.fore_color.rgb = colour
    bg.line.fill.background()
    bg.shadow.inherit = False
    return bg


def add_text(slide, x, y, w, h, text, *, size=18, bold=False, colour=TEXT_DARK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font='Calibri'):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = colour
    run.font.name = font
    return tb


def add_chip(slide, x, y, text, *, fill=GOLD, txt=DEEP_PURPLE, w=2.0, h=0.4):
    chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    chip.adjustments[0] = 0.5
    chip.fill.solid()
    chip.fill.fore_color.rgb = fill
    chip.line.fill.background()
    tf = chip.text_frame
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = txt
    run.font.name = 'Calibri'
    return chip


def add_box(slide, x, y, w, h, *, fill=None, line=DIVIDER, dashed=True):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    box.adjustments[0] = 0.04
    if fill:
        box.fill.solid()
        box.fill.fore_color.rgb = fill
    else:
        box.fill.background()
    box.line.color.rgb = line
    box.line.width = Pt(1.25)
    if dashed:
        ln = box.line._get_or_add_ln()
        prst = ln.find(qn('a:prstDash'))
        if prst is None:
            from lxml import etree
            prst = etree.SubElement(ln, qn('a:prstDash'))
        prst.set('val', 'dash')
    return box


def add_placeholder_box(slide, x, y, w, h, label):
    add_box(slide, x, y, w, h, fill=RGBColor(0xFF, 0xFF, 0xFF))
    add_text(slide, Inches(x), Inches(y + h/2 - 0.18), Inches(w), Inches(0.4),
             label, size=11, colour=TEXT_MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_footer(slide, page_num, total=12):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, SH - Inches(0.45), SW, Inches(0.45))
    bar.fill.solid()
    bar.fill.fore_color.rgb = DEEP_PURPLE
    bar.line.fill.background()
    add_text(slide, Inches(0.5), SH - Inches(0.42), Inches(6), Inches(0.4),
             'YOUR APP NAME · The Big Pitch', size=10, bold=True, colour=GOLD, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, SW - Inches(2.0), SH - Inches(0.42), Inches(1.5), Inches(0.4),
             f'Slide {page_num} / {total}', size=10, colour=RGBColor(0xCC, 0xCC, 0xDD),
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def add_topbar(slide, label, num):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, Inches(0.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()
    add_chip(slide, 0.5, 0.3, f'SLIDE {num} · {label.upper()}', w=3.5, h=0.4)


# ============================================================
# SLIDE 1 — TITLE
# ============================================================
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
# Decorative purple band
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.4), SW, Inches(2.4))
band.fill.solid()
band.fill.fore_color.rgb = DEEP_PURPLE
band.line.fill.background()
# Tagline chip
add_chip(s, 0.5, 0.5, '⚡ THE BIG PITCH', w=2.2, h=0.4)
# School badge top-right
add_school_badge(s, x_in=12.4, y_in=0.35, logo_h_in=0.7, on_dark=True)
# Logo placeholder
logo_w, logo_h = 2.0, 2.0
logo_x, logo_y = (13.333 - logo_w) / 2, 1.4
add_box(s, logo_x, logo_y, logo_w, logo_h, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=True)
add_text(s, Inches(logo_x), Inches(logo_y + 0.8), Inches(logo_w), Inches(0.4),
         '[ YOUR LOGO ]', size=12, bold=True, colour=TEXT_MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# App name
add_text(s, Inches(0), Inches(3.7), SW, Inches(1.2), 'YOUR APP NAME',
         size=72, bold=True, colour=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# Tagline
add_text(s, Inches(0), Inches(4.9), SW, Inches(0.6), 'Your tagline goes here — under 10 words, snappy.',
         size=22, colour=RGBColor(0xC9, 0xC9, 0xFF), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# Team line
add_text(s, Inches(0), Inches(5.8), SW, Inches(0.4), 'Pitched by [Team Name]',
         size=14, bold=True, colour=ORANGE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(6.2), SW, Inches(0.4), 'Member 1   ·   Member 2   ·   Member 3   ·   Member 4',
         size=12, colour=RGBColor(0xCC, 0xCC, 0xDD), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ============================================================
# SLIDE 2 — THE PROBLEM
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'The Problem', 2)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'The Problem',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(10), Inches(0.5),
         'What\'s broken in the world that your app fixes?',
         size=16, colour=TEXT_MUTED)
# Big problem statement box
add_box(s, 0.5, 2.4, 7.5, 1.7, fill=RGBColor(0xFF, 0xFF, 0xFF))
add_text(s, Inches(0.7), Inches(2.5), Inches(7.2), Inches(0.4),
         'PROBLEM STATEMENT', size=10, bold=True, colour=GOLD)
add_text(s, Inches(0.7), Inches(2.85), Inches(7.2), Inches(1.2),
         '"People struggle to ____________ because ____________ ."',
         size=22, bold=True, colour=DEEP_PURPLE, anchor=MSO_ANCHOR.MIDDLE)
# Stat / quote sidebar
add_box(s, 8.3, 2.4, 4.5, 1.7, fill=DEEP_PURPLE, line=DEEP_PURPLE, dashed=False)
add_text(s, Inches(8.5), Inches(2.5), Inches(4.1), Inches(0.4),
         'EVIDENCE', size=10, bold=True, colour=GOLD)
add_text(s, Inches(8.5), Inches(2.85), Inches(4.1), Inches(1.2),
         '"Drop a quote here from your interviews — or a real-world statistic."',
         size=14, colour=RGBColor(0xFF, 0xFF, 0xFF), anchor=MSO_ANCHOR.MIDDLE)
# Three context bullets
for i, label in enumerate(['Who it affects', 'How often', 'Why it matters']):
    bx = 0.5 + i * 4.27
    add_box(s, bx, 4.4, 4.0, 1.9, fill=RGBColor(0xFF, 0xFF, 0xFF))
    add_text(s, Inches(bx + 0.2), Inches(4.55), Inches(3.7), Inches(0.4),
             label.upper(), size=10, bold=True, colour=GOLD)
    add_text(s, Inches(bx + 0.2), Inches(4.95), Inches(3.7), Inches(1.3),
             '[ Replace with your text — 1 to 2 short sentences. ]',
             size=12, colour=TEXT_DARK)
add_footer(s, 2)


# ============================================================
# SLIDE 3 — OUR SOLUTION
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'Our Solution', 3)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'Our Solution',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(10), Inches(0.5),
         'One sentence: what your app does. One image: what it looks like.',
         size=16, colour=TEXT_MUTED)
# One-liner box
add_box(s, 0.5, 2.5, 6.5, 4.0, fill=GOLD, line=GOLD, dashed=False)
add_text(s, Inches(0.7), Inches(2.7), Inches(6.1), Inches(0.4),
         'OUR APP IN ONE SENTENCE', size=10, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(3.2), Inches(6.1), Inches(3.0),
         '"YourApp is a [type of app] that helps [target user] to [main benefit]."',
         size=24, bold=True, colour=DEEP_PURPLE, anchor=MSO_ANCHOR.MIDDLE)
# Mock-up area
add_placeholder_box(s, 7.3, 2.5, 5.5, 4.0,
                    '[ Drop a screenshot / mock-up of your app here ]')
add_footer(s, 3)


# ============================================================
# SLIDE 4 — MEET THE TEAM
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'Meet the Team', 4)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'Meet the Team',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(10), Inches(0.5),
         'Real start-ups invest in real people. Show off the team.',
         size=16, colour=TEXT_MUTED)
# 4 team cards
roles = [('CEO', '👔'), ('Lead Designer', '🎨'), ('Product Manager', '⚙️'), ('Marketing Lead', '📣')]
for i, (role, emoji) in enumerate(roles):
    cx = 0.5 + i * 3.21
    add_box(s, cx, 2.5, 3.0, 4.0, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
    # Avatar circle
    av = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx + 0.85), Inches(2.7), Inches(1.3), Inches(1.3))
    av.fill.solid()
    av.fill.fore_color.rgb = DEEP_PURPLE
    av.line.fill.background()
    add_text(s, Inches(cx + 0.85), Inches(2.85), Inches(1.3), Inches(1.0),
             emoji, size=42, colour=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx + 0.1), Inches(4.15), Inches(2.8), Inches(0.4),
             '[ NAME ]', size=14, bold=True, colour=DEEP_PURPLE, align=PP_ALIGN.CENTER)
    add_text(s, Inches(cx + 0.1), Inches(4.55), Inches(2.8), Inches(0.4),
             role.upper(), size=10, bold=True, colour=GOLD, align=PP_ALIGN.CENTER)
    add_text(s, Inches(cx + 0.15), Inches(5.0), Inches(2.7), Inches(1.4),
             '[ One sentence about what they bring to the team. ]',
             size=11, colour=TEXT_DARK, align=PP_ALIGN.CENTER)
add_footer(s, 4)


# ============================================================
# SLIDE 5 — TARGET USER
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'Target User', 5)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'Target User',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(10), Inches(0.5),
         'Meet the person we built this for.',
         size=16, colour=TEXT_MUTED)
# Persona avatar
av = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), Inches(2.7), Inches(2.5), Inches(2.5))
av.fill.solid()
av.fill.fore_color.rgb = ORANGE
av.line.fill.background()
add_text(s, Inches(0.8), Inches(3.2), Inches(2.5), Inches(1.5),
         '👤', size=80, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, colour=RGBColor(0xFF, 0xFF, 0xFF))
add_text(s, Inches(0.8), Inches(5.3), Inches(2.5), Inches(0.4),
         '[ Persona Name ]', size=18, bold=True, colour=DEEP_PURPLE, align=PP_ALIGN.CENTER)
add_text(s, Inches(0.8), Inches(5.7), Inches(2.5), Inches(0.4),
         'Age [__] · [School / Job]', size=12, colour=TEXT_MUTED, align=PP_ALIGN.CENTER)
# Persona detail boxes
for i, (label, prompt) in enumerate([
    ('Hobbies', 'What they love doing.'),
    ('A typical day', 'Walk us through their routine.'),
    ('Biggest frustration', 'The pain point your app solves.'),
    ('Why they\'d download', 'Why YourApp specifically.')
]):
    col = i % 2
    row = i // 2
    bx = 4.0 + col * 4.5
    by = 2.5 + row * 1.95
    add_box(s, bx, by, 4.2, 1.75, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
    add_text(s, Inches(bx + 0.2), Inches(by + 0.1), Inches(4.0), Inches(0.4),
             label.upper(), size=10, bold=True, colour=GOLD)
    add_text(s, Inches(bx + 0.2), Inches(by + 0.5), Inches(4.0), Inches(1.2),
             f'[ {prompt} ]', size=12, colour=TEXT_DARK)
add_footer(s, 5)


# ============================================================
# SLIDE 6 — APP WALKTHROUGH
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'App Walkthrough', 6)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'App Walkthrough',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'Three of our key screens — talk the audience through what happens on each.',
         size=16, colour=TEXT_MUTED)
# 3 phone mock-ups
labels = ['Home Screen', 'Main Feature', 'Profile / Settings']
for i, label in enumerate(labels):
    cx = 1.2 + i * 4.0
    # Phone frame
    phone = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(2.5), Inches(2.4), Inches(4.3))
    phone.adjustments[0] = 0.08
    phone.fill.solid()
    phone.fill.fore_color.rgb = RGBColor(0x1A, 0x1A, 0x2A)
    phone.line.color.rgb = DEEP_PURPLE
    phone.line.width = Pt(2)
    # Screen
    screen = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx + 0.12), Inches(2.7), Inches(2.16), Inches(3.9))
    screen.adjustments[0] = 0.04
    screen.fill.solid()
    screen.fill.fore_color.rgb = LIGHT_BG
    screen.line.fill.background()
    add_text(s, Inches(cx), Inches(4.2), Inches(2.4), Inches(0.5),
             '[ Drop screen image ]', size=10, colour=TEXT_MUTED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx - 0.3), Inches(6.95), Inches(3.0), Inches(0.4),
             label.upper(), size=11, bold=True, colour=DEEP_PURPLE, align=PP_ALIGN.CENTER)
add_footer(s, 6)


# ============================================================
# SLIDE 7 — KEY FEATURES
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'Key Features', 7)
add_text(s, Inches(0.5), Inches(0.95), Inches(10), Inches(0.7), 'Key Features',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'The 5 must-have features that make YourApp work.',
         size=16, colour=TEXT_MUTED)
icons = ['✨', '🎯', '⚡', '🔐', '📊']
for i in range(5):
    col = i % 3
    row = i // 3
    cx = 0.5 + col * 4.27
    cy = 2.5 + row * 2.3
    add_box(s, cx, cy, 4.0, 2.1, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
    # Icon
    ic = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx + 0.2), Inches(cy + 0.2), Inches(0.7), Inches(0.7))
    ic.fill.solid()
    ic.fill.fore_color.rgb = GOLD
    ic.line.fill.background()
    add_text(s, Inches(cx + 0.2), Inches(cy + 0.2), Inches(0.7), Inches(0.7),
             icons[i], size=20, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx + 1.05), Inches(cy + 0.25), Inches(2.8), Inches(0.4),
             f'FEATURE {i+1}', size=10, bold=True, colour=GOLD)
    add_text(s, Inches(cx + 1.05), Inches(cy + 0.55), Inches(2.8), Inches(0.4),
             '[ Feature name ]', size=14, bold=True, colour=DEEP_PURPLE)
    add_text(s, Inches(cx + 0.2), Inches(cy + 1.1), Inches(3.6), Inches(0.9),
             '[ One sentence: exactly what this feature does. ]',
             size=11, colour=TEXT_DARK)
add_footer(s, 7)


# ============================================================
# SLIDE 8 — WHAT MAKES US DIFFERENT
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'What Makes Us Different', 8)
add_text(s, Inches(0.5), Inches(0.95), Inches(12), Inches(0.7), 'What Makes Us Different',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'Our two USPs — and why we beat the competition.',
         size=16, colour=TEXT_MUTED)
# 2 USP cards
for i, (label, emoji) in enumerate([('USP 1', '🚀'), ('USP 2', '💎')]):
    cx = 0.5 + i * 4.5
    add_box(s, cx, 2.5, 4.2, 2.4, fill=DEEP_PURPLE, line=DEEP_PURPLE, dashed=False)
    add_text(s, Inches(cx + 0.3), Inches(2.7), Inches(0.6), Inches(0.6),
             emoji, size=28, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx + 1.0), Inches(2.7), Inches(3.0), Inches(0.4),
             label, size=10, bold=True, colour=GOLD)
    add_text(s, Inches(cx + 1.0), Inches(3.05), Inches(3.0), Inches(0.5),
             '[ USP name ]', size=18, bold=True, colour=RGBColor(0xFF, 0xFF, 0xFF))
    add_text(s, Inches(cx + 0.3), Inches(3.7), Inches(3.7), Inches(1.1),
             '[ One sentence: why this is unique to us. ]',
             size=12, colour=RGBColor(0xCC, 0xCC, 0xDD))
# Comparison table
add_box(s, 9.4, 2.5, 3.4, 4.4, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
add_text(s, Inches(9.6), Inches(2.7), Inches(3.0), Inches(0.4),
         'VS. COMPETITORS', size=10, bold=True, colour=GOLD)
for i, line in enumerate(['✓  We have feature X', '✓  We have feature Y', '✗  They don\'t have X',
                          '✗  They don\'t have Y', '✓  Cheaper / faster / smarter']):
    add_text(s, Inches(9.6), Inches(3.2 + i * 0.7), Inches(3.0), Inches(0.6),
             line, size=12, colour=TEXT_DARK)
# Bottom panel
add_box(s, 0.5, 5.1, 8.7, 1.8, fill=GOLD, line=GOLD, dashed=False)
add_text(s, Inches(0.7), Inches(5.3), Inches(8.3), Inches(0.4),
         'WHY PICK US INSTEAD OF [Competitor]?', size=11, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(5.7), Inches(8.3), Inches(1.1),
         '[ Two-sentence answer that puts the audience on your side. ]',
         size=14, bold=True, colour=DEEP_PURPLE)
add_footer(s, 8)


# ============================================================
# SLIDE 9 — THE MARKET
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'The Market', 9)
add_text(s, Inches(0.5), Inches(0.95), Inches(12), Inches(0.7), 'The Market',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'How big is our potential audience? Where do we launch first?',
         size=16, colour=TEXT_MUTED)
# Big numbers
for i, (num, label) in enumerate([('XXX,XXX', 'Potential users'),
                                  ('£XX', 'Average per user / year'),
                                  ('XX', 'Cities at launch')]):
    cx = 0.5 + i * 4.27
    add_box(s, cx, 2.5, 4.0, 2.5, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
    add_text(s, Inches(cx), Inches(2.85), Inches(4.0), Inches(1.2),
             num, size=44, bold=True, colour=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx), Inches(4.1), Inches(4.0), Inches(0.4),
             label.upper(), size=11, bold=True, colour=DEEP_PURPLE, align=PP_ALIGN.CENTER)
# Launch plan
add_box(s, 0.5, 5.2, 12.3, 1.7, fill=DEEP_PURPLE, line=DEEP_PURPLE, dashed=False)
add_text(s, Inches(0.8), Inches(5.4), Inches(11.7), Inches(0.4),
         'WHERE WE LAUNCH FIRST + HOW WE GROW', size=11, bold=True, colour=GOLD)
add_text(s, Inches(0.8), Inches(5.8), Inches(11.7), Inches(1.0),
         '[ Launch in [where]. After [X] months expand to [where]. Long-term goal: [where]. ]',
         size=14, colour=RGBColor(0xFF, 0xFF, 0xFF))
add_footer(s, 9)


# ============================================================
# SLIDE 10 — HOW WE MAKE MONEY
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'How We Make Money', 10)
add_text(s, Inches(0.5), Inches(0.95), Inches(12), Inches(0.7), 'How We Make Money',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'Investors want returns. Here\'s the model.',
         size=16, colour=TEXT_MUTED)
# Model card (left)
add_box(s, 0.5, 2.5, 6.0, 4.4, fill=GOLD, line=GOLD, dashed=False)
add_text(s, Inches(0.7), Inches(2.7), Inches(5.6), Inches(0.4),
         'OUR MONETISATION MODEL', size=11, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(3.1), Inches(5.6), Inches(0.7),
         '[ Free with ads / Freemium / Subscription / Paid / In-app ]',
         size=22, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(4.0), Inches(5.6), Inches(0.4),
         'PRICE', size=10, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(4.4), Inches(5.6), Inches(0.5),
         '£X.XX [ per month / per year / per download ]',
         size=18, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(5.2), Inches(5.6), Inches(0.4),
         'WHY THIS WORKS FOR OUR AUDIENCE', size=10, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(5.6), Inches(5.6), Inches(1.2),
         '[ One sentence: why this model fits the people we are targeting. ]',
         size=12, colour=DEEP_PURPLE)
# Estimate card (right)
add_box(s, 6.8, 2.5, 6.0, 4.4, fill=DEEP_PURPLE, line=DEEP_PURPLE, dashed=False)
add_text(s, Inches(7.0), Inches(2.7), Inches(5.6), Inches(0.4),
         'IF 1,000 PEOPLE DOWNLOAD IN MONTH 1', size=11, bold=True, colour=GOLD)
add_text(s, Inches(7.0), Inches(3.4), Inches(5.6), Inches(1.2),
         '£XX,XXX', size=60, bold=True, colour=GOLD, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(7.0), Inches(5.0), Inches(5.6), Inches(0.4),
         'OUR WORKING OUT', size=10, bold=True, colour=GOLD)
add_text(s, Inches(7.0), Inches(5.4), Inches(5.6), Inches(1.4),
         '[ Show your maths: 1,000 × £X = £Y. ]',
         size=12, colour=RGBColor(0xCC, 0xCC, 0xDD))
add_footer(s, 10)


# ============================================================
# SLIDE 11 — MARKETING PLAN
# ============================================================
s = prs.slides.add_slide(BLANK)
add_background(s)
add_topbar(s, 'Marketing Plan', 11)
add_text(s, Inches(0.5), Inches(0.95), Inches(12), Inches(0.7), 'Marketing Plan',
         size=44, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.5), Inches(1.7), Inches(12), Inches(0.5),
         'How the world hears about YourApp.',
         size=16, colour=TEXT_MUTED)
# Campaign banner
add_box(s, 0.5, 2.4, 12.3, 0.9, fill=GOLD, line=GOLD, dashed=False)
add_text(s, Inches(0.7), Inches(2.5), Inches(11.9), Inches(0.4),
         'CAMPAIGN NAME', size=10, bold=True, colour=DEEP_PURPLE)
add_text(s, Inches(0.7), Inches(2.85), Inches(11.9), Inches(0.45),
         '#YourCampaignHashtag', size=20, bold=True, colour=DEEP_PURPLE)
# 3 platforms
icons = ['📱', '🎬', '📰']
plats = ['Platform 1', 'Platform 2', 'Platform 3']
for i in range(3):
    cx = 0.5 + i * 2.85
    add_box(s, cx, 3.6, 2.6, 2.2, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
    add_text(s, Inches(cx), Inches(3.75), Inches(2.6), Inches(0.6),
             icons[i], size=28, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx), Inches(4.4), Inches(2.6), Inches(0.4),
             plats[i].upper(), size=11, bold=True, colour=GOLD, align=PP_ALIGN.CENTER)
    add_text(s, Inches(cx + 0.15), Inches(4.8), Inches(2.3), Inches(0.9),
             '[ Why we picked this platform — 1 sentence. ]',
             size=10, colour=TEXT_DARK, align=PP_ALIGN.CENTER)
# Mock post + launch idea
add_box(s, 9.1, 3.6, 3.7, 2.2, fill=DEEP_PURPLE, line=DEEP_PURPLE, dashed=False)
add_text(s, Inches(9.3), Inches(3.75), Inches(3.3), Inches(0.4),
         'OUR LAUNCH DAY IDEA', size=10, bold=True, colour=GOLD)
add_text(s, Inches(9.3), Inches(4.15), Inches(3.3), Inches(1.5),
         '[ One exciting thing on day 1 that gets people talking. ]',
         size=12, colour=RGBColor(0xFF, 0xFF, 0xFF))
# Mock post
add_box(s, 0.5, 6.0, 12.3, 0.9, fill=RGBColor(0xFF, 0xFF, 0xFF), dashed=False, line=DIVIDER)
add_text(s, Inches(0.7), Inches(6.1), Inches(11.9), Inches(0.3),
         'MOCK SOCIAL POST', size=9, bold=True, colour=GOLD)
add_text(s, Inches(0.7), Inches(6.4), Inches(11.9), Inches(0.5),
         '"[ The exact caption you would post on launch day. ]"',
         size=13, bold=True, colour=DEEP_PURPLE)
add_footer(s, 11)


# ============================================================
# SLIDE 12 — THE ASK / CLOSING
# ============================================================
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(2.9), SW, Inches(2.2))
band.fill.solid()
band.fill.fore_color.rgb = DEEP_PURPLE
band.line.fill.background()
add_chip(s, 0.5, 0.5, '⚡ THE ASK', w=1.6, h=0.4)
# School badge top-right
add_school_badge(s, x_in=12.4, y_in=0.35, logo_h_in=0.7, on_dark=True)
# Tagline (call back)
add_text(s, Inches(0), Inches(1.5), SW, Inches(0.6), 'Your tagline goes here.',
         size=22, colour=ORANGE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# The ask
add_text(s, Inches(0), Inches(2.4), SW, Inches(1.5), 'We are seeking',
         size=24, colour=RGBColor(0xC9, 0xC9, 0xFF), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(2.9), SW, Inches(1.5), '£XXX,XXX',
         size=88, bold=True, colour=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(4.5), SW, Inches(0.5),
         'in exchange for [ X% ] of the company.',
         size=18, colour=RGBColor(0xC9, 0xC9, 0xFF), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(5.4), SW, Inches(0.5),
         'Together we\'ll [ what you\'ll achieve with the funding ].',
         size=14, colour=RGBColor(0xCC, 0xCC, 0xDD), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(6.4), SW, Inches(0.5),
         'ANY QUESTIONS?',
         size=22, bold=True, colour=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ---------- Save ----------
import os
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'AppDen_Pitch_Template.pptx')
prs.save(out)
print(f'Saved: {out}')
print(f'Slides: {len(prs.slides)}')
