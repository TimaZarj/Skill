"""
Clean rebuild of the timeline slide by editing it IN-PLACE (index 11).
Avoids delete/re-insert zip corruption issues.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
import lxml.etree as etree

# ── Colours (Tax Refunds.pptx palette) ──────────────────────────
ACCENT1  = RGBColor(0x1C, 0xAD, 0xE4)
ACCENT2  = RGBColor(0x26, 0x83, 0xC6)
ACCENT3  = RGBColor(0x27, 0xCE, 0xD7)
ACCENT4  = RGBColor(0x42, 0xBA, 0x97)
DARK     = RGBColor(0x33, 0x5B, 0x74)
ACCENT5  = RGBColor(0x3E, 0x88, 0x53)
ACCENT6  = RGBColor(0x62, 0xA3, 0x9F)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
LT_GRAY  = RGBColor(0xDF, 0xE3, 0xE5)
MED_GRAY = RGBColor(0x55, 0x55, 0x55)
FONT     = "Tw Cen MT"

W = Inches(13.33)
H = Inches(7.5)

NODE_COLORS = [ACCENT2, ACCENT1, ACCENT3, ACCENT4, DARK, ACCENT5, ACCENT6]


# ── Helpers ──────────────────────────────────────────────────────

def add_rect(slide, l, t, w, h, fill):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s

def add_oval(slide, l, t, w, h, fill):
    s = slide.shapes.add_shape(9, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s

def txb(slide, text, l, t, w, h,
        size=16, bold=False, color=RGBColor(0,0,0),
        align=PP_ALIGN.CENTER, italic=False):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text
    r.font.name = FONT; r.font.size = Pt(size)
    r.font.bold = bold; r.font.italic = italic
    r.font.color.rgb = color
    return tb

def clear_slide(slide):
    """Remove every shape from the slide's spTree except the background placeholder."""
    sp_tree = slide.shapes._spTree
    # collect all child elements that are shapes/groups/pictures
    to_remove = []
    for child in list(sp_tree):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'):
            to_remove.append(child)
    for el in to_remove:
        sp_tree.remove(el)

def set_notes(slide, text):
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    tf.text = text


# ── Load ─────────────────────────────────────────────────────────

prs = Presentation(r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx")
slide = prs.slides[11]   # timeline slide (0-indexed)
clear_slide(slide)       # wipe all existing shapes


# ══════════════════════════════════════════════════════════════════
#  CLEAN TIMELINE
# ══════════════════════════════════════════════════════════════════

# 1. White background
add_rect(slide, 0, 0, W, H, WHITE)

# 2. Header bar
add_rect(slide, 0, 0, W, Inches(1.42), ACCENT1)
add_rect(slide, 0, Inches(1.42), W, Inches(0.07), ACCENT3)
add_rect(slide, Inches(0.28), Inches(0.20), Inches(0.08), Inches(1.0), WHITE)  # left pip

txb(slide, "Tax Filing Journey  —  2025",
    Inches(0.50), Inches(0.16), Inches(11.5), Inches(0.82),
    size=38, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

txb(slide, "From the end of the tax year to receiving your family benefits — step by step",
    Inches(0.50), Inches(0.90), Inches(11.5), Inches(0.46),
    size=15, color=RGBColor(0xDF, 0xF7, 0xFF), align=PP_ALIGN.LEFT, italic=True)

# 3. Timeline backbone
TL_Y    = Inches(4.0)
TL_LEFT = Inches(0.75)
TL_W    = W - Inches(1.5)
LINE_H  = Inches(0.10)

add_rect(slide, TL_LEFT, TL_Y, TL_W, LINE_H, ACCENT1)
# Arrow tip
add_rect(slide, TL_LEFT + TL_W,             TL_Y - Inches(0.10), Inches(0.14), LINE_H + Inches(0.20), ACCENT1)
add_rect(slide, TL_LEFT + TL_W + Inches(0.13), TL_Y - Inches(0.04), Inches(0.09), LINE_H + Inches(0.08), ACCENT1)

# 4. Nodes ────────────────────────────────────────────────────────
#  (icon, date, title, above_line)
NODES = [
    ("📂", "Jan 1",             "Tax Year\nCloses",     True),
    ("📋", "Late Feb",          "Slips\nArrive",         False),
    ("🖥️",  "Feb 24",           "NETFILE\nOpens",        True),
    ("🗓️",  "Mar 1",            "RRSP\nDeadline",        False),
    ("📅", "Apr 30",            "Filing\nDeadline",     True),
    ("✉️",  "2–4 Weeks",        "Notice of\nAssessment",False),
    ("💰", "Ongoing",           "Benefits\nArrive!",    True),
]

NOTES_COLOR = [ACCENT2, ACCENT1, ACCENT3, DARK, RGBColor(0xC0,0x39,0x2B), ACCENT5, ACCENT4]

NR      = Inches(0.62)    # node radius — larger for breathing room
ICON_PT = 36
DATE_PT = 14
TITL_PT = 20
TICK_H  = Inches(0.55)

# Evenly spread node x-positions
xs = [TL_LEFT + (i / (len(NODES) - 1)) * TL_W for i in range(len(NODES))]

for i, ((icon, date, title, above), color, cx) in enumerate(
        zip(NODES, NOTES_COLOR, xs)):

    cy = TL_Y + LINE_H / 2

    # Soft halo behind circle
    halo = RGBColor(
        min(255, color[0] + 80),
        min(255, color[1] + 80),
        min(255, color[2] + 80),
    )
    gr = Inches(0.12)
    add_oval(slide, cx - NR - gr, cy - NR - gr,
             (NR + gr) * 2, (NR + gr) * 2, halo)

    # Main circle
    add_oval(slide, cx - NR, cy - NR, NR * 2, NR * 2, color)

    # Icon
    txb(slide, icon,
        cx - NR, cy - Inches(0.40),
        NR * 2, Inches(0.72),
        size=ICON_PT, color=WHITE)

    # Connector tick + labels
    if above:
        add_rect(slide, cx - Inches(0.04), cy - NR - TICK_H,
                 Inches(0.08), TICK_H, color)
        # Date  (closer to line)
        txb(slide, date,
            cx - Inches(1.3), cy - NR - TICK_H - Inches(0.42),
            Inches(2.6), Inches(0.40),
            size=DATE_PT, bold=True, color=color)
        # Title (further from line)
        txb(slide, title,
            cx - Inches(1.3), cy - NR - TICK_H - Inches(0.42) - Inches(0.60),
            Inches(2.6), Inches(0.64),
            size=TITL_PT, bold=True, color=DARK)
    else:
        add_rect(slide, cx - Inches(0.04), cy + NR,
                 Inches(0.08), TICK_H, color)
        txb(slide, date,
            cx - Inches(1.3), cy + NR + TICK_H + Inches(0.05),
            Inches(2.6), Inches(0.40),
            size=DATE_PT, bold=True, color=color)
        txb(slide, title,
            cx - Inches(1.3), cy + NR + TICK_H + Inches(0.05) + Inches(0.42),
            Inches(2.6), Inches(0.64),
            size=TITL_PT, bold=True, color=DARK)

# 5. Footer
add_rect(slide, 0, H - Inches(0.33), W, Inches(0.33), LT_GRAY)
txb(slide, "canada.ca/taxes   |   simpletax.ca (free)   |   CRA Phone: 1-800-959-8281",
    Inches(0.3), H - Inches(0.31), W - Inches(0.6), Inches(0.28),
    size=10, color=MED_GRAY)


# 6. Speaker notes ─────────────────────────────────────────────────
notes = """\
SPEAKER NOTES — Tax Filing Timeline (2025 Tax Year)
Use these details to guide the discussion at each step.

──────────────────────────────────────────────
📂  Jan 1, 2026 — TAX YEAR CLOSES
──────────────────────────────────────────────
• The 2025 tax year officially ends December 31, 2025.
• This is a good time to start a folder (paper or digital) for all receipts.
• Employers and financial institutions have until the last day of February 2026 to send slips.
• If you moved to Canada during 2025, you are a resident for tax purposes from your arrival date.

──────────────────────────────────────────────
📋  Late February 2026 — SLIPS ARRIVE
──────────────────────────────────────────────
Expect to receive:
  • T4 — from every employer (employment income, CPP, EI deductions)
  • T5 — from your bank (interest, dividends on savings/investments)
  • T4A — pension, scholarships, RESP withdrawals, COVID-era benefits
  • T3 — mutual fund or ETF distributions
Also gather:
  • Child care receipts (ask daycare/babysitter for official receipts with their name/SIN)
  • Medical receipts (prescriptions, dental, vision, physio)
  • RC66 form if you haven't applied for Canada Child Benefit (CCB) yet
  • Last year's Notice of Assessment (NOA) — needed to verify CRA identity

──────────────────────────────────────────────
🖥️  Feb 24, 2026 — NETFILE OPENS
──────────────────────────────────────────────
• CRA begins accepting electronically-filed returns.
• Recommended FREE software: Wealthsimple Tax (simpletax.ca) — English & French, works on phone/tablet.
• Use "Auto-fill my Return" — log into CRA My Account inside the software and it imports all your slips automatically.
• First-time filers who have NEVER filed in Canada: you may need to mail a paper return first, then register for CRA My Account after receiving your NOA.

──────────────────────────────────────────────
🗓️  March 1, 2026 — RRSP DEADLINE
──────────────────────────────────────────────
• Last day to contribute to your RRSP and apply the deduction to your 2025 tax return.
• Contribution limit = 18% of your 2024 earned income, maximum $31,560.
• Check your available RRSP room in CRA My Account (RRSP & savings section).
• Unused room carries forward every year — it never expires.
• RRSP contributions directly reduce your taxable income dollar-for-dollar.

──────────────────────────────────────────────
📅  April 30, 2026 — FILING DEADLINE ⚠️
──────────────────────────────────────────────
• MOST IMPORTANT DATE for families and employees.
• If you owe money and file late, CRA charges 5% interest per year starting May 1.
• Self-employed individuals (and their spouses) have until June 15 to FILE — but any balance owing is still due April 30.
• Filing late = Canada Child Benefit (CCB) and GST/HST payments may STOP.
• Filing even with $0 income is required to keep receiving all family benefits.
• Tip: file even a "nil" return — it protects your benefit entitlements.

──────────────────────────────────────────────
✉️  2–4 Weeks Later — NOTICE OF ASSESSMENT (NOA)
──────────────────────────────────────────────
• CRA sends a Notice of Assessment (NOA) confirming your return was received and processed.
• Find it in CRA My Account → Tax returns → Notice of Assessment.
• Key things to check on your NOA:
    - Your RRSP contribution room for next year (line 18 of NOA)
    - Any balance owing or refund amount
    - Benefit calculation amounts (CCB, GST)
• KEEP YOUR NOA every year — required for:
    - Mortgage applications
    - Sponsoring family members
    - University/college financial aid
    - Verifying identity with CRA

──────────────────────────────────────────────
💰  Ongoing — BENEFITS ARRIVE!
──────────────────────────────────────────────
Canada Child Benefit (CCB) — paid monthly (around the 20th):
  • Up to ~$7,787/year per child under 6
  • Up to ~$6,570/year per child aged 6–17
  • Tax-free; based on family net income

GST/HST Credit — paid quarterly (Jan, Apr, Jul, Oct):
  • ~$519/adult + ~$137/child per year (2025 estimates)
  • Tax-free; automatic when you file

NL Child Benefit + NL Income Supplement:
  • Paid alongside CCB and GST — no separate application
  • Based on your Newfoundland & Labrador residency on December 31

Reminder: EVERY year you must file your return to keep receiving these benefits.
If your income changes significantly, your CCB amount will be recalculated.
"""

set_notes(slide, notes)

# Save
out = r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx"
prs.save(out)
print(f"Done — saved to {out}")
print(f"Total slides: {len(prs.slides)}")
