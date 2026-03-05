"""
Replace the existing timeline slide (index 11) with a clean version.
- Only icons, dates, and one-line titles on the slide
- Full descriptions moved to speaker notes
- Bigger fonts, more breathing room
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn, nsmap
import lxml.etree as etree

# ── Colour palette (from Tax Refunds.pptx theme) ──────────────────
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

def set_notes(slide, text):
    """Add speaker notes to a slide."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


# ── Delete existing timeline slide (index 11) ────────────────────

def delete_slide(prs, index):
    xml_slides = prs.slides._sldIdLst
    slides_list = list(xml_slides)
    sldId = slides_list[index]
    # Get rId and drop the relationship
    rId = sldId.get(
        '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    )
    if rId:
        prs.part.drop_rel(rId)
    xml_slides.remove(sldId)

def insert_slide_at(prs, slide, index):
    xml_slides = prs.slides._sldIdLst
    slides_list = list(xml_slides)
    new_elem = slides_list[-1]
    xml_slides.remove(new_elem)
    slides_list[index].addprevious(new_elem)


# ── Load, delete old, rebuild ────────────────────────────────────

prs = Presentation(r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx")
delete_slide(prs, 11)   # remove old cluttered timeline

slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank

# ══════════════════════════════════════════════════════════════════
#  CLEAN TIMELINE SLIDE
# ══════════════════════════════════════════════════════════════════

# 1. White background
add_rect(slide, 0, 0, W, H, WHITE)

# 2. Header bar
add_rect(slide, 0, 0, W, Inches(1.4), ACCENT1)
add_rect(slide, 0, Inches(1.4), W, Inches(0.07), ACCENT3)   # accent stripe
add_rect(slide, Inches(0.28), Inches(0.22), Inches(0.07), Inches(0.95), WHITE)  # left pip

txb(slide, "Tax Filing Journey  —  2025 Tax Year",
    Inches(0.48), Inches(0.18), Inches(11), Inches(0.78),
    size=34, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

txb(slide, "From the last day of the tax year to receiving your family benefits",
    Inches(0.48), Inches(0.88), Inches(11), Inches(0.46),
    size=15, color=RGBColor(0xDF, 0xF7, 0xFF), align=PP_ALIGN.LEFT, italic=True)

# 3. Timeline backbone
TL_Y    = Inches(3.85)
TL_LEFT = Inches(0.7)
TL_W    = W - Inches(1.4)
LINE_H  = Inches(0.10)

add_rect(slide, TL_LEFT, TL_Y, TL_W, LINE_H, ACCENT1)

# Arrowhead
add_rect(slide, TL_LEFT + TL_W,           TL_Y - Inches(0.10), Inches(0.13), LINE_H + Inches(0.20), ACCENT1)
add_rect(slide, TL_LEFT + TL_W + Inches(0.12), TL_Y - Inches(0.04), Inches(0.09), LINE_H + Inches(0.08), ACCENT1)

# 4. Nodes  (icon, date, title, above_line, full_note)
NODES = [
    ("📂", "Jan 1, 2026",       "Tax Year\nEnds",        True,
     "The 2025 tax year officially closes on December 31, 2025. "
     "Start gathering your T4, T5, and other slips. "
     "Employers have until the last day of February to mail slips."),

    ("📋", "Late Feb 2026",     "Slips Arrive",          False,
     "T4 (employment income), T5 (investments), T4A (other income) and T3 slips "
     "arrive from your employer and financial institutions. "
     "Also collect child care receipts, medical receipts, and your SIN cards."),

    ("🖥️",  "Feb 24, 2026",     "NETFILE Opens",         True,
     "CRA begins accepting electronically-filed 2025 tax returns. "
     "Log into your CRA My Account, choose a free NETFILE-certified platform "
     "(e.g., Wealthsimple Tax / SimpleTax), and start filing."),

    ("🗓️",  "Mar 1, 2026",      "RRSP\nDeadline",        False,
     "Last day to contribute to your RRSP and claim the deduction on your 2025 return. "
     "Contribute up to 18% of your 2024 earned income (max $31,560). "
     "Unused room carries forward indefinitely."),

    ("📅", "Apr 30, 2026",      "Filing\nDeadline",      True,
     "MOST IMPORTANT DATE. Filing deadline for individuals and families. "
     "If you owe tax, interest starts May 1 even if you are self-employed. "
     "Late filing = benefits (CCB, GST) may stop. File on time even with $0 income."),

    ("✉️",  "2–4 Weeks Later",  "Notice of\nAssessment", False,
     "CRA sends a Notice of Assessment (NOA) confirming your return was processed. "
     "Check it in CRA My Account. Verify your RRSP room, benefit amounts, and any balance. "
     "Keep your NOA — you will need it every year as proof of income."),

    ("💰", "Monthly/Quarterly", "Benefits\nArrive!",     True,
     "Canada Child Benefit (CCB) is paid monthly — up to ~$7,787/yr per child under 6. "
     "GST/HST Credit is paid quarterly (~$519/adult + ~$137/child per year). "
     "NL Child Benefit and NL Income Supplement are also paid automatically once you file."),
]

NR      = Inches(0.60)    # node radius (large, clean)
ICON_PT = 34              # emoji size
DATE_PT = 13              # date font size
TITL_PT = 19              # title font size
TICK_H  = Inches(0.55)    # connector height

xs = [TL_LEFT + (i / (len(NODES) - 1)) * TL_W for i in range(len(NODES))]

for i, ((icon, date, title, above, note), color, cx) in enumerate(
        zip(NODES, NODE_COLORS, xs)):

    cy = TL_Y + LINE_H / 2   # vertical centre of backbone

    # Outer glow ring
    gr = Inches(0.10)
    glow_color = RGBColor(
        min(255, int(color[0] * 0.55 + 255 * 0.45)),
        min(255, int(color[1] * 0.55 + 255 * 0.45)),
        min(255, int(color[2] * 0.55 + 255 * 0.45)),
    )
    add_oval(slide, cx - NR - gr, cy - NR - gr, (NR + gr) * 2, (NR + gr) * 2, glow_color)

    # Main circle
    add_oval(slide, cx - NR, cy - NR, NR * 2, NR * 2, color)

    # Icon centred in circle
    txb(slide, icon,
        cx - NR, cy - Inches(0.38),
        NR * 2, Inches(0.68),
        size=ICON_PT, color=WHITE, align=PP_ALIGN.CENTER)

    if above:
        # Tick going UP
        add_rect(slide, cx - Inches(0.04), cy - NR - TICK_H,
                 Inches(0.08), TICK_H, color)
        # Date
        txb(slide, date,
            cx - Inches(1.2), cy - NR - TICK_H - Inches(0.40),
            Inches(2.4), Inches(0.38),
            size=DATE_PT, bold=True, color=color, align=PP_ALIGN.CENTER)
        # Title
        txb(slide, title,
            cx - Inches(1.2), cy - NR - TICK_H - Inches(0.40) - Inches(0.56),
            Inches(2.4), Inches(0.60),
            size=TITL_PT, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    else:
        # Tick going DOWN
        add_rect(slide, cx - Inches(0.04), cy + NR,
                 Inches(0.08), TICK_H, color)
        # Date
        txb(slide, date,
            cx - Inches(1.2), cy + NR + TICK_H + Inches(0.05),
            Inches(2.4), Inches(0.38),
            size=DATE_PT, bold=True, color=color, align=PP_ALIGN.CENTER)
        # Title
        txb(slide, title,
            cx - Inches(1.2), cy + NR + TICK_H + Inches(0.05) + Inches(0.38),
            Inches(2.4), Inches(0.60),
            size=TITL_PT, bold=True, color=DARK, align=PP_ALIGN.CENTER)

# 5. Footer bar
add_rect(slide, 0, H - Inches(0.32), W, Inches(0.32), LT_GRAY)
txb(slide, "canada.ca/taxes   |   simpletax.ca   |   CRA Phone: 1-800-959-8281",
    Inches(0.3), H - Inches(0.30), W - Inches(0.6), Inches(0.26),
    size=10, color=MED_GRAY, align=PP_ALIGN.CENTER)

# 6. Speaker notes — full details
notes_text = """TAX FILING TIMELINE — SPEAKER NOTES (2025 Tax Year)

NODE 1 — Jan 1, 2026: Tax Year Ends
The 2025 tax year officially closes on December 31, 2025.
Start gathering your T4, T5, and other slips.
Employers have until the last day of February to mail slips.
• Tip: start a folder (paper or digital) for all your receipts.

NODE 2 — Late Feb 2026: Slips Arrive
T4 (employment income), T5 (investments), T4A (other income) and T3 slips arrive from your employer and financial institutions.
Also collect:
• Child care receipts (ask your daycare for official receipts)
• Medical expense receipts (prescriptions, dental, vision)
• SIN cards for yourself and all children
• Last year's Notice of Assessment (NOA)

NODE 3 — Feb 24, 2026: NETFILE Opens
CRA begins accepting electronically-filed 2025 tax returns.
Log into your CRA My Account (my.cra-arc.gc.ca).
Choose a free NETFILE-certified platform — Wealthsimple Tax (simpletax.ca) is recommended for newcomers.
Use "Auto-fill my Return" to import your slips directly from CRA.

NODE 4 — Mar 1, 2026: RRSP Deadline
Last day to contribute to your RRSP and claim the deduction on your 2025 tax return.
• Contribution limit = 18% of your 2024 earned income, max $31,560
• Unused room carries forward indefinitely — check it in CRA My Account
• Even a small RRSP contribution reduces your taxable income

NODE 5 — Apr 30, 2026: Filing Deadline ⚠️ MOST IMPORTANT
This is the filing deadline for MOST individuals and families.
• If you owe tax, interest starts May 1 even if you are self-employed
• If you are self-employed: you have until June 15, 2026 to file — but any balance owing is still due April 30
• Late filing = your CCB and GST/HST payments may be delayed or stopped
• File on time even if your income was $0 — benefits are tied to filing

NODE 6 — 2–4 Weeks Later: Notice of Assessment (NOA)
CRA sends a Notice of Assessment (NOA) confirming your return was processed.
Check it in CRA My Account under "Tax returns."
• Verify your RRSP contribution room for next year
• Check that your benefit amounts (CCB, GST) are correct
• Keep your NOA every year — it is required for mortgage applications, sponsorship, and to verify identity with CRA

NODE 7 — Monthly/Quarterly: Benefits Arrive! 🎉
Canada Child Benefit (CCB): paid monthly on the 20th.
• Up to ~$7,787/year per child under 6
• Up to ~$6,570/year per child aged 6–17
• Based on family net income — file every year to keep receiving it

GST/HST Credit: paid quarterly (January, April, July, October).
• Approx. $519/adult + $137/child per year (2025 rates)

NL Child Benefit + NL Income Supplement: paid alongside CCB and GST.
These are automatic once you file your return. No separate application needed.

REMINDER FOR PARENTS — Always:
1. File even with $0 income
2. Register all children for CCB using form RC66
3. Keep your address and banking info updated in CRA My Account
4. File your spouse's return at the same time for maximum family benefits
"""

set_notes(slide, notes_text)

# 7. Insert at position 11 (same slot as old timeline)
insert_slide_at(prs, slide, 11)

out = r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx"
prs.save(out)
print(f"Saved — {len(prs.slides)} slides total.")
