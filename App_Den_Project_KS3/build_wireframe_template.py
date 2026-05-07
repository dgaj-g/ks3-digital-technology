"""Generate AppDen_Wireframe_Template.pptx — 6 blank phone-frame slides + intro."""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

DEEP_PURPLE = RGBColor(0x30, 0x2B, 0x63)
NAVY = RGBColor(0x0F, 0x0C, 0x29)
GOLD = RGBColor(0xFF, 0xD7, 0x00)
LIGHT_BG = RGBColor(0xF8, 0xF8, 0xFC)
DIVIDER = RGBColor(0xE0, 0xE0, 0xEA)
TEXT_DARK = RGBColor(0x22, 0x22, 0x33)
TEXT_MUTED = RGBColor(0x88, 0x88, 0x99)
GRID_LINE = RGBColor(0xEE, 0xEE, 0xF4)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]

import os as _os
LOGO_PATH = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'school-logo.png')
SCHOOL_NAME = "St Mary's Grammar School, Magherafelt"


def add_text(slide, x, y, w, h, text, *, size=18, bold=False, colour=TEXT_DARK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = colour
    run.font.name = 'Calibri'
    return tb


def add_bg(slide, colour=LIGHT_BG):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    bg.fill.solid()
    bg.fill.fore_color.rgb = colour
    bg.line.fill.background()
    return bg


def add_topbar(slide, label):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, Inches(0.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()
    chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(0.3), Inches(3.5), Inches(0.4))
    chip.adjustments[0] = 0.5
    chip.fill.solid()
    chip.fill.fore_color.rgb = GOLD
    chip.line.fill.background()
    tf = chip.text_frame
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = label
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = DEEP_PURPLE


def add_phone_frame(slide, cx_in, cy_in, w_in=2.6, h_in=5.4):
    """Build a phone frame with notch, status bar, and a screen canvas. Returns (screen_x, screen_y, screen_w, screen_h) in EMU."""
    # Outer phone body
    phone = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(cx_in), Inches(cy_in), Inches(w_in), Inches(h_in))
    phone.adjustments[0] = 0.08
    phone.fill.solid()
    phone.fill.fore_color.rgb = RGBColor(0x1A, 0x1A, 0x2A)
    phone.line.color.rgb = DEEP_PURPLE
    phone.line.width = Pt(2.5)
    # Inner bezel
    bezel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(cx_in + 0.12), Inches(cy_in + 0.12),
                                   Inches(w_in - 0.24), Inches(h_in - 0.24))
    bezel.adjustments[0] = 0.04
    bezel.fill.solid()
    bezel.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    bezel.line.fill.background()
    # Notch
    notch_w = w_in * 0.35
    notch = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(cx_in + (w_in - notch_w) / 2), Inches(cy_in + 0.12),
                                   Inches(notch_w), Inches(0.25))
    notch.adjustments[0] = 0.5
    notch.fill.solid()
    notch.fill.fore_color.rgb = RGBColor(0x1A, 0x1A, 0x2A)
    notch.line.fill.background()
    # Status bar text
    add_text(slide, Inches(cx_in + 0.25), Inches(cy_in + 0.12), Inches(0.5), Inches(0.25),
             '9:41', size=8, bold=True, colour=TEXT_DARK, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, Inches(cx_in + w_in - 0.85), Inches(cy_in + 0.12), Inches(0.6), Inches(0.25),
             '●●● ●●', size=8, bold=True, colour=TEXT_DARK, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
    # Home indicator
    home = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                  Inches(cx_in + (w_in - 1.0) / 2), Inches(cy_in + h_in - 0.32),
                                  Inches(1.0), Inches(0.06))
    home.adjustments[0] = 0.5
    home.fill.solid()
    home.fill.fore_color.rgb = RGBColor(0xCC, 0xCC, 0xD8)
    home.line.fill.background()
    # Screen canvas (where students draw)
    sx = cx_in + 0.18
    sy = cy_in + 0.45
    sw = w_in - 0.36
    sh = h_in - 0.95
    canvas = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                    Inches(sx), Inches(sy), Inches(sw), Inches(sh))
    canvas.adjustments[0] = 0.02
    canvas.fill.solid()
    canvas.fill.fore_color.rgb = LIGHT_BG
    canvas.line.color.rgb = DIVIDER
    canvas.line.width = Pt(0.75)
    # Make the canvas line dashed
    ln = canvas.line._get_or_add_ln()
    prst = etree.SubElement(ln, qn('a:prstDash'))
    prst.set('val', 'dash')
    return sx, sy, sw, sh


def screen_slide(slide_num, total, screen_label, hint):
    s = prs.slides.add_slide(BLANK)
    add_bg(s)
    add_topbar(s, f'WIREFRAME · SCREEN {slide_num} OF {total}')

    # Screen title
    add_text(s, Inches(0.5), Inches(0.95), Inches(8), Inches(0.6),
             screen_label, size=36, bold=True, colour=DEEP_PURPLE)
    add_text(s, Inches(0.5), Inches(1.55), Inches(8), Inches(0.5),
             hint, size=14, colour=TEXT_MUTED)

    # Phone frame on left
    add_phone_frame(s, cx_in=1.5, cy_in=1.95, w_in=2.7, h_in=5.0)

    # Right-side prompts
    px = 5.5
    add_text(s, Inches(px), Inches(2.0), Inches(7.0), Inches(0.4),
             'PLAN YOUR SCREEN', size=12, bold=True, colour=GOLD)
    add_text(s, Inches(px), Inches(2.4), Inches(7.0), Inches(0.4),
             'Screen name', size=10, bold=True, colour=DEEP_PURPLE)
    name_box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(px), Inches(2.7), Inches(7.2), Inches(0.5))
    name_box.adjustments[0] = 0.04
    name_box.fill.solid()
    name_box.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    name_box.line.color.rgb = DIVIDER
    name_box.line.width = Pt(1)

    add_text(s, Inches(px), Inches(3.4), Inches(7.0), Inches(0.4),
             'Purpose (1 sentence)', size=10, bold=True, colour=DEEP_PURPLE)
    purp_box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                   Inches(px), Inches(3.7), Inches(7.2), Inches(1.0))
    purp_box.adjustments[0] = 0.03
    purp_box.fill.solid()
    purp_box.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    purp_box.line.color.rgb = DIVIDER
    purp_box.line.width = Pt(1)

    add_text(s, Inches(px), Inches(4.85), Inches(7.0), Inches(0.4),
             'Key elements on this screen (tick all that apply)', size=10, bold=True, colour=DEEP_PURPLE)
    elements = [
        '☐  Logo / app name', '☐  Search bar', '☐  Navigation menu',
        '☐  Buttons (CTA)', '☐  Image / video', '☐  Form fields',
        '☐  List / feed', '☐  Profile picture', '☐  Settings icon'
    ]
    for i, el in enumerate(elements):
        col = i % 3
        row = i // 3
        add_text(s, Inches(px + col * 2.4), Inches(5.2 + row * 0.4), Inches(2.4), Inches(0.4),
                 el, size=11, colour=TEXT_DARK)

    add_text(s, Inches(px), Inches(6.5), Inches(7.0), Inches(0.4),
             'Tip — keep it simple. Boxes for sections, lines for text, circles for buttons.',
             size=10, colour=TEXT_MUTED)


# ============================================================
# COVER / INSTRUCTIONS SLIDE
# ============================================================
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.0), SW, Inches(2.0))
band.fill.solid()
band.fill.fore_color.rgb = DEEP_PURPLE
band.line.fill.background()

# Chip
chip = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(0.5), Inches(2.4), Inches(0.4))
chip.adjustments[0] = 0.5
chip.fill.solid()
chip.fill.fore_color.rgb = GOLD
chip.line.fill.background()
ctf = chip.text_frame
ctf.margin_left = ctf.margin_right = Inches(0.1)
cp = ctf.paragraphs[0]
cp.alignment = PP_ALIGN.CENTER
crun = cp.add_run()
crun.text = '🎨 STAGE 5 · WIREFRAMES'
crun.font.size = Pt(11)
crun.font.bold = True
crun.font.color.rgb = DEEP_PURPLE

# School badge top-right
s.shapes.add_picture(LOGO_PATH, Inches(12.4), Inches(0.35), height=Inches(0.7))
add_text(s, Inches(7.9), Inches(0.55), Inches(4.4), Inches(0.4),
         SCHOOL_NAME, size=11, bold=True, colour=GOLD, align=PP_ALIGN.RIGHT)

add_text(s, Inches(0), Inches(1.3), SW, Inches(1.2),
         'Wireframe Template', size=64, bold=True, colour=GOLD,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(0), Inches(2.5), SW, Inches(0.6),
         'Six blank phone screens — sketch your app inside the frames.',
         size=20, colour=RGBColor(0xC9, 0xC9, 0xFF), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# Required screens list
add_text(s, Inches(2.0), Inches(3.5), Inches(9.3), Inches(0.4),
         'YOU MUST DESIGN ALL 6 SCREENS', size=11, bold=True, colour=GOLD, align=PP_ALIGN.CENTER)
required = [
    ('1', 'Login / Sign-Up'),
    ('2', 'Home / Main Menu'),
    ('3', 'Main Feature in Use'),
    ('4', 'Settings / Profile'),
    ('5', 'Your Choice'),
    ('6', 'Your Choice'),
]
for i, (n, name) in enumerate(required):
    col = i % 3
    row = i // 3
    cx = 2.0 + col * 3.1
    cy = 4.0 + row * 1.2
    box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(2.9), Inches(1.0))
    box.adjustments[0] = 0.1
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    box.line.color.rgb = GOLD
    box.line.width = Pt(1.5)
    add_text(s, Inches(cx + 0.2), Inches(cy + 0.1), Inches(0.5), Inches(0.8),
             n, size=32, bold=True, colour=GOLD, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(cx + 0.8), Inches(cy + 0.15), Inches(2.0), Inches(0.4),
             'SCREEN', size=9, bold=True, colour=DEEP_PURPLE)
    add_text(s, Inches(cx + 0.8), Inches(cy + 0.45), Inches(2.0), Inches(0.5),
             name, size=14, bold=True, colour=DEEP_PURPLE)

add_text(s, Inches(0), Inches(6.7), SW, Inches(0.4),
         'HOW TO USE', size=11, bold=True, colour=GOLD,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(1), Inches(7.0), Inches(11.3), Inches(0.5),
         'Click into the dashed phone screen on each slide. Use shapes, text, lines and arrows to design your app. Don\'t worry about colour or icons — focus on layout.',
         size=11, colour=RGBColor(0xCC, 0xCC, 0xDD), align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ============================================================
# 6 WIREFRAME SLIDES
# ============================================================
screens = [
    ('Screen 1 · Login / Sign-Up', 'How does a new user create an account or log in?'),
    ('Screen 2 · Home / Main Menu', 'The first screen a user sees after logging in. Show the main navigation.'),
    ('Screen 3 · Main Feature in Use', 'The most important thing your app does — show it in action.'),
    ('Screen 4 · Settings / Profile', 'Where the user manages their account, preferences, or profile.'),
    ('Screen 5 · Your Choice', 'A screen of your choosing — be specific about what it does.'),
    ('Screen 6 · Your Choice', 'A screen of your choosing — be specific about what it does.'),
]
for i, (label, hint) in enumerate(screens):
    screen_slide(i + 1, 6, label, hint)


# ---------- Save ----------
import os
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'AppDen_Wireframe_Template.pptx')
prs.save(out)
print(f'Saved: {out}')
print(f'Slides: {len(prs.slides)}')
