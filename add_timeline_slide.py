"""
Add a visual timeline slide to NL_Tax_Basics_Newcomers_2025.pptx
Matching the style of Tax Refunds.pptx (D:\IMNL)
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
import copy, lxml.etree as etree

# ── Colours from Tax Refunds.pptx theme ──────────────────────────
ACCENT1   = RGBColor(0x1C, 0xAD, 0xE4)   # bright cyan-blue  (primary)
ACCENT2   = RGBColor(0x26, 0x83, 0xC6)   # medium blue
ACCENT3   = RGBColor(0x27, 0xCE, 0xD7)   # teal
ACCENT4   = RGBColor(0x42, 0xBA, 0x97)   # green-teal
ACCENT5   = RGBColor(0x3E, 0x88, 0x53)   # green
ACCENT6   = RGBColor(0x62, 0xA3, 0x9F)   # muted teal
DARK      = RGBColor(0x33, 0x5B, 0x74)   # dark blue-gray  (dk2)
LT_GRAY   = RGBColor(0xDF, 0xE3, 0xE5)   # light gray      (lt2)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
BLACK     = RGBColor(0x00, 0x00, 0x00)
MED_GRAY  = RGBColor(0x55, 0x55, 0x55)

# Node colours cycling through the palette
NODE_COLORS = [ACCENT2, ACCENT1, ACCENT3, ACCENT4, DARK, ACCENT5, ACCENT6]

FONT = "Tw Cen MT"   # main font from Tax Refunds.pptx

W = Inches(13.33)
H = Inches(7.5)


# ──────────────────────────────────────────────────────────────────
# Helper functions
# ──────────────────────────────────────────────────────────────────

def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    from pptx.util import Emu
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_oval(slide, left, top, width, height, fill_color):
    from pptx.oxml.ns import qn
    shape = slide.shapes.add_shape(9, left, top, width, height)  # 9 = OVAL
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def txb(slide, text, left, top, width, height,
        font_size=14, bold=False, color=BLACK,
        align=PP_ALIGN.CENTER, italic=False, font_name=FONT, wrap=True):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def txb_multiline(slide, lines, left, top, width, height,
                  font_size=12, bold=False, color=BLACK,
                  align=PP_ALIGN.CENTER, font_name=FONT):
    """Add a textbox with multiple paragraphs."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for line in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color
    return tb


# ──────────────────────────────────────────────────────────────────
# Slide insertion helper (insert at specific index)
# ──────────────────────────────────────────────────────────────────

def insert_slide_at(prs, slide, index):
    """Move the last slide (just added) to the given index."""
    xml_slides = prs.slides._sldIdLst
    slides_list = list(xml_slides)
    # The newly added slide is always last
    new_slide_elem = slides_list[-1]
    xml_slides.remove(new_slide_elem)
    # Insert before the slide at `index`
    ref = slides_list[index]
    ref.addprevious(new_slide_elem)


# ──────────────────────────────────────────────────────────────────
# Open existing presentation
# ──────────────────────────────────────────────────────────────────

prs = Presentation(r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx")

# Use a blank layout
blank_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank_layout)


# ══════════════════════════════════════════════════════════════════
# TIMELINE SLIDE
# ══════════════════════════════════════════════════════════════════

# ── 1. Background ─────────────────────────────────────────────────
add_rect(slide, 0, 0, W, H, WHITE)

# ── 2. Header bar (matches Tax Refunds content slide style) ───────
add_rect(slide, 0, 0, W, Inches(1.35), ACCENT1)

# Thin accent line under header
add_rect(slide, 0, Inches(1.35), W, Inches(0.06), ACCENT3)

# Vertical left accent line (matches slide 2 sidebar style)
add_rect(slide, Inches(0.25), Inches(0.25), Inches(0.07), Inches(0.85), WHITE)

# Header title
txb(slide, "Tax Filing Timeline  —  2025 Tax Year",
    Inches(0.45), Inches(0.2), Inches(10.5), Inches(0.75),
    font_size=32, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

txb(slide, "From gathering documents to receiving your benefits — here's the full journey",
    Inches(0.45), Inches(0.88), Inches(11.5), Inches(0.42),
    font_size=14, color=RGBColor(0xDF, 0xF7, 0xFF), align=PP_ALIGN.LEFT, italic=True)

# ── 3. Timeline backbone ──────────────────────────────────────────
TL_Y    = Inches(4.05)          # vertical centre of the timeline line
TL_LEFT = Inches(0.65)
TL_W    = W - Inches(1.3)

# Shadow line
add_rect(slide, TL_LEFT, TL_Y + Inches(0.06), TL_W, Inches(0.09),
         RGBColor(0xCC, 0xCC, 0xCC))
# Main line
add_rect(slide, TL_LEFT, TL_Y, TL_W, Inches(0.09), ACCENT1)

# Arrow head (right end) — triangle via narrow rects
add_rect(slide, TL_LEFT + TL_W, TL_Y - Inches(0.08),
         Inches(0.12), Inches(0.25), ACCENT1)
add_rect(slide, TL_LEFT + TL_W + Inches(0.10), TL_Y - Inches(0.04),
         Inches(0.07), Inches(0.17), ACCENT1)

# ── 4. Timeline nodes ─────────────────────────────────────────────
# Each node: (x_center, color, emoji, date_label, title, desc_lines, above)
#   above=True  -> date & title ABOVE line, desc below
#   above=False -> date & title BELOW line, desc above

NODES = [
    # x_fraction, color, icon, date, title, [desc], above
    (0.06,  ACCENT2,  "📂",  "Jan 1, 2026",    "Tax Year Ends",
     ["2025 tax year closes.", "Start collecting all slips."], True),

    (0.21,  ACCENT1,  "📋",  "Late Feb 2026",  "Gather Slips",
     ["T4, T5, T4A arrive", "from employers & banks."], False),

    (0.36,  ACCENT3,  "🏦",  "Feb 24, 2026",   "NETFILE Opens",
     ["CRA accepts e-filed", "returns from today."], True),

    (0.51,  ACCENT4,  "🖥️",  "Mar–Apr 2026",   "File Your Return",
     ["Use free software.", "Claim all family benefits."], False),

    (0.65,  DARK,     "📅",  "Apr 30, 2026",   "Deadline",
     ["Most families must", "file by this date!"], True),

    (0.79,  ACCENT5,  "✉️",  "2–4 Weeks Later","Notice of",
     ["Assessment arrives", "from CRA. Review it."], False),

    (0.93,  ACCENT6,  "💰",  "Ongoing",        "Benefits Arrive!",
     ["CCB monthly.", "GST/HST quarterly."], True),
]

NODE_R     = Inches(0.42)   # circle radius (visual)
ICON_SZ    = 28             # emoji font size
DATE_SZ    = 11
TITLE_SZ   = 13
DESC_SZ    = 11
ABOVE_TITLE_Y_OFFSET = Inches(0.75)   # how far above the line the title sits
BELOW_TITLE_Y_OFFSET = Inches(0.30)   # how far below the line the title sits

for frac, color, icon, date, title, desc, above in NODES:
    cx = TL_LEFT + frac * TL_W
    cy = TL_Y + Inches(0.045)  # centre of backbone

    # Outer glow ring
    add_oval(slide,
             cx - NODE_R - Inches(0.07),
             cy - NODE_R - Inches(0.07),
             (NODE_R + Inches(0.07)) * 2,
             (NODE_R + Inches(0.07)) * 2,
             RGBColor(int(color[0]*0.7), int(color[1]*0.7), int(color[2]*0.7)))

    # Main circle
    circle = add_oval(slide,
                      cx - NODE_R, cy - NODE_R,
                      NODE_R * 2, NODE_R * 2,
                      color)

    # Inner white circle (ring effect)
    INNER_R = NODE_R - Inches(0.06)
    add_oval(slide,
             cx - INNER_R, cy - INNER_R,
             INNER_R * 2, INNER_R * 2,
             color)

    # Icon inside circle
    txb(slide, icon,
        cx - NODE_R, cy - Inches(0.26),
        NODE_R * 2, Inches(0.50),
        font_size=ICON_SZ, color=WHITE, align=PP_ALIGN.CENTER)

    # Connector tick (vertical line from circle to text area)
    TICK_H = Inches(0.45)
    if above:
        tick_top = cy - NODE_R - TICK_H
        add_rect(slide, cx - Inches(0.025), tick_top, Inches(0.05), TICK_H,
                 color)
        # Date label
        txb(slide, date,
            cx - Inches(1.05), tick_top - Inches(0.32),
            Inches(2.1), Inches(0.3),
            font_size=DATE_SZ, color=color, bold=True, align=PP_ALIGN.CENTER)
        # Title
        txb(slide, title,
            cx - Inches(1.1), tick_top - Inches(0.32) - Inches(0.32),
            Inches(2.2), Inches(0.32),
            font_size=TITLE_SZ, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        # Description (below line)
        desc_y = cy + NODE_R + Inches(0.12)
        for j, dline in enumerate(desc):
            txb(slide, dline,
                cx - Inches(1.1), desc_y + j * Inches(0.28),
                Inches(2.2), Inches(0.3),
                font_size=DESC_SZ, color=MED_GRAY, align=PP_ALIGN.CENTER)
    else:
        tick_top = cy + NODE_R
        add_rect(slide, cx - Inches(0.025), tick_top, Inches(0.05), TICK_H,
                 color)
        # Date label
        txb(slide, date,
            cx - Inches(1.05), tick_top + TICK_H + Inches(0.02),
            Inches(2.1), Inches(0.3),
            font_size=DATE_SZ, color=color, bold=True, align=PP_ALIGN.CENTER)
        # Title
        txb(slide, title,
            cx - Inches(1.1), tick_top + TICK_H + Inches(0.02) + Inches(0.3),
            Inches(2.2), Inches(0.32),
            font_size=TITLE_SZ, bold=True, color=DARK, align=PP_ALIGN.CENTER)
        # Description (above line)
        desc_start = cy - NODE_R - Inches(0.12) - len(desc) * Inches(0.28)
        for j, dline in enumerate(desc):
            txb(slide, dline,
                cx - Inches(1.1), desc_start + j * Inches(0.28),
                Inches(2.2), Inches(0.3),
                font_size=DESC_SZ, color=MED_GRAY, align=PP_ALIGN.CENTER)

# ── 5. Action boxes at bottom ────────────────────────────────────
ACTIONS = [
    (ACCENT2, "STEP 1", "Collect all slips\n(T4, T5, childcare receipts)"),
    (ACCENT1, "STEP 2", "Create or log into\nyour CRA My Account"),
    (ACCENT3, "STEP 3", "File FREE using\nWealthsimple Tax"),
    (ACCENT4, "STEP 4", "Check benefits &\nNOA in 2–4 weeks"),
]

box_w = Inches(2.9)
box_h = Inches(0.85)
box_y = H - Inches(1.1)
gap   = (W - 4 * box_w) / 5

for k, (color, step, action) in enumerate(ACTIONS):
    bx = gap + k * (box_w + gap)

    # Shadow
    add_rect(slide, bx + Inches(0.05), box_y + Inches(0.05), box_w, box_h,
             RGBColor(0xCC, 0xCC, 0xCC))
    # Box
    add_rect(slide, bx, box_y, box_w, box_h, color)

    # Step label pill
    add_rect(slide, bx + Inches(0.12), box_y + Inches(0.08),
             Inches(0.7), Inches(0.24), WHITE)
    txb(slide, step,
        bx + Inches(0.12), box_y + Inches(0.06),
        Inches(0.7), Inches(0.26),
        font_size=9, bold=True, color=color, align=PP_ALIGN.CENTER)

    txb(slide, action,
        bx + Inches(0.12), box_y + Inches(0.34),
        box_w - Inches(0.24), Inches(0.5),
        font_size=12, bold=False, color=WHITE, align=PP_ALIGN.CENTER)

# ── 6. Page number / footer ──────────────────────────────────────
add_rect(slide, 0, H - Inches(0.28), W, Inches(0.28), LT_GRAY)
txb(slide, "canada.ca/taxes  |  simpletax.ca  |  CRA: 1-800-959-8281",
    Inches(0.3), H - Inches(0.26), W - Inches(0.6), Inches(0.24),
    font_size=9, color=MED_GRAY, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════
# Move new slide to position 10 (after Step-by-Step slide, index 10)
# Slides 0-9 = first 10, slide 10 = Mistakes&Tips, so put timeline after Step-by-Step (slide 10 = index 10)
# Current order: 0=Title,1=Why,2=Dates,3=Docs,4=CRA-first,5=CRA-existing,
#                6=Federal,7=NL,8=Other,9=Platforms,10=Steps,11=Mistakes,12=Resources,13=Checklist,14=Refs
# Insert timeline at index 11 (after Steps slide)
# ══════════════════════════════════════════════════════════════════
insert_slide_at(prs, slide, 11)

out = r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx"
prs.save(out)
print(f"Done! Saved to: {out}")
print(f"Total slides: {len(prs.slides)}")
