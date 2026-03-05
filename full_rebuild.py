"""
Full rebuild of NL 2025 Tax.pptx using Tax Refunds.pptx as the template.
- Inherits the theme, master, fonts, and colour palette
- Matches the exact layout pattern: Title left | Content panel right | Logo bottom-right
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

# ── Theme colours (from Tax Refunds.pptx) ──────────────────────────
A1   = RGBColor(0x1C, 0xAD, 0xE4)   # accent1  – cyan-blue
A2   = RGBColor(0x26, 0x83, 0xC6)   # accent2  – medium blue
A3   = RGBColor(0x27, 0xCE, 0xD7)   # accent3  – teal
A4   = RGBColor(0x42, 0xBA, 0x97)   # accent4  – green-teal
A5   = RGBColor(0x3E, 0x88, 0x53)   # accent5  – green
A6   = RGBColor(0x62, 0xA3, 0x9F)   # accent6  – muted teal
DARK = RGBColor(0x33, 0x5B, 0x74)   # dk2      – dark blue-grey
LG   = RGBColor(0xDF, 0xE3, 0xE5)   # lt2      – light grey
WHT  = RGBColor(0xFF, 0xFF, 0xFF)
BLK  = RGBColor(0x22, 0x22, 0x22)
MGR  = RGBColor(0x55, 0x55, 0x55)
WARN = RGBColor(0xE7, 0x4C, 0x3C)   # red for warnings
FONT = "Tw Cen MT"

W = Inches(13.33)
H = Inches(7.5)

LOGO = r"C:\Users\Lenovo\AppData\Local\Temp\tax_images\image2.JPG"
IMG_Q  = r"C:\Users\Lenovo\AppData\Local\Temp\tax_images\image11.png"
IMG_TY = r"C:\Users\Lenovo\AppData\Local\Temp\tax_images\image13.png"

# ── Helpers ────────────────────────────────────────────────────────

def rect(slide, l, t, w, h, fill, alpha=None):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s

def oval(slide, l, t, w, h, fill):
    s = slide.shapes.add_shape(9, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s

def tb(slide, text, l, t, w, h,
       sz=18, bold=False, color=BLK,
       align=PP_ALIGN.LEFT, italic=False, wrap=True):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame; tf.word_wrap = wrap
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text
    r.font.name = FONT; r.font.size = Pt(sz)
    r.font.bold = bold; r.font.italic = italic
    r.font.color.rgb = color
    return box

def tb_lines(slide, lines, l, t, w, h,
             sz=18, bold=False, color=BLK,
             align=PP_ALIGN.LEFT, spacing=2, line_bold=None):
    """Multi-paragraph textbox. lines can be list of str or (str, bool) for per-line bold."""
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame; tf.word_wrap = True
    first = True
    for item in lines:
        if isinstance(item, tuple):
            txt, lb = item
        else:
            txt, lb = item, bold
        if first:
            p = tf.paragraphs[0]; first = False
        else:
            p = tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(spacing)
        r = p.add_run(); r.text = txt
        r.font.name = FONT; r.font.size = Pt(sz)
        r.font.bold = lb; r.font.color.rgb = color
    return box

def logo(slide):
    """Add the IMNL logo at bottom-right (matches Tax Refunds placement)."""
    if os.path.exists(LOGO):
        slide.shapes.add_picture(LOGO,
            Inches(11.45), Inches(6.72), Inches(1.71), Inches(0.78))

def right_panel(slide, header, items, color=A1,
                l=Inches(6.85), t=Inches(1.45), w=Inches(6.15), h=Inches(5.75)):
    """Accent-coloured right panel with header and bullet items."""
    # Shadow
    rect(slide, l + Inches(0.06), t + Inches(0.06), w, h,
         RGBColor(max(0,color[0]-60), max(0,color[1]-60), max(0,color[2]-60)))
    rect(slide, l, t, w, h, color)
    # Header bar inside
    rect(slide, l, t, w, Inches(0.55),
         RGBColor(max(0,color[0]-30), max(0,color[1]-30), max(0,color[2]-30)))
    tb(slide, header, l + Inches(0.18), t + Inches(0.06),
       w - Inches(0.36), Inches(0.45),
       sz=17, bold=True, color=WHT, align=PP_ALIGN.LEFT)
    # Items
    y = t + Inches(0.65)
    ih = (h - Inches(0.75)) / max(len(items), 1)
    for item in items:
        tb(slide, f"  \u25b6  {item}",
           l + Inches(0.12), y, w - Inches(0.24), ih,
           sz=14, color=WHT, align=PP_ALIGN.LEFT)
        y += ih

def title_bar(slide, title, subtitle=None, color=DARK):
    """Left-aligned title with accent underline (content slide header)."""
    tb(slide, title,
       Inches(0.65), Inches(0.38), Inches(6.0), Inches(0.72),
       sz=30, bold=True, color=color, align=PP_ALIGN.LEFT)
    if subtitle:
        tb(slide, subtitle,
           Inches(0.65), Inches(1.02), Inches(6.0), Inches(0.36),
           sz=13, color=MGR, italic=True, align=PP_ALIGN.LEFT)
    # Accent underline
    rect(slide, Inches(0.65), Inches(1.25), Inches(6.0), Inches(0.05), A1)

def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text

def clear_slide(slide):
    sp_tree = slide.shapes._spTree
    for child in list(sp_tree):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'):
            sp_tree.remove(child)

# ══════════════════════════════════════════════════════════════════
# Open Tax Refunds.pptx as template, wipe all slides
# ══════════════════════════════════════════════════════════════════

prs = Presentation(r"D:\IMNL\Tax Refunds.pptx")
BLANK = prs.slide_layouts[6]   # Blank layout (slideLayout7)
TITLE_L = prs.slide_layouts[0]  # Title Slide layout

# Remove all existing slides
sldIdLst = prs.slides._sldIdLst
for sldId in list(sldIdLst):
    rId = sldId.get(
        '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    if rId:
        try: prs.part.drop_rel(rId)
        except: pass
    sldIdLst.remove(sldId)


# ══════════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE  (matches Tax Refunds title slide exactly)
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
# Top section: accent1 rectangle (full width, top 5 in)
rect(s, 0, 0, W, Inches(5.0), A1)
# White oval cutout at bottom of top section (curved edge effect)
oval(s, -Inches(1), 0, W + Inches(2), Inches(5.0), WHT)
# Re-add the top section OVER the oval (so oval cuts into it from below)
rect(s, 0, 0, W, Inches(4.4), A1)

# Bottom strip accent
rect(s, 0, Inches(5.5), W, Inches(1.65), A2)

# Logo large, centred in top area
if os.path.exists(LOGO):
    s.shapes.add_picture(LOGO, Inches(5.0), Inches(0.4), Inches(3.3), Inches(3.3))

# Title
tb(s, "TAX BASICS FOR NEWCOMERS",
   Inches(0.5), Inches(4.65), Inches(8.0), Inches(0.75),
   sz=36, bold=True, color=WHT, align=PP_ALIGN.LEFT)
tb(s, "Newfoundland & Labrador  \u2022  2025 Tax Year",
   Inches(0.5), Inches(5.38), Inches(8.0), Inches(0.45),
   sz=20, color=LG, align=PP_ALIGN.LEFT)

# Right side subtitle
tb(s, "A Practical Guide for",
   Inches(9.5), Inches(4.85), Inches(3.5), Inches(0.38),
   sz=16, color=LG, align=PP_ALIGN.RIGHT, italic=True)
tb(s, "Newcomer Families",
   Inches(9.5), Inches(5.22), Inches(3.5), Inches(0.45),
   sz=22, bold=True, color=WHT, align=PP_ALIGN.RIGHT)

# Footer note
tb(s, "canada.ca/taxes   \u2022   simpletax.ca   \u2022   CRA: 1-800-959-8281",
   Inches(0.5), Inches(6.95), Inches(12.3), Inches(0.35),
   sz=11, color=LG, align=PP_ALIGN.CENTER, italic=True)


# ══════════════════════════════════════════════════════════════════
# SLIDE 2 — WHAT'S INSIDE (left sidebar + right topics list)
# matches Tax Refunds slide 2 TOC style
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
# Left sidebar
rect(s, 0, 0, Inches(4.8), H, A1)
# Vertical line separator
rect(s, Inches(4.8), Inches(0.4), Inches(0.06), H - Inches(0.8), A2)

tb(s, "What's\nInside",
   Inches(0.25), Inches(1.5), Inches(4.3), Inches(2.2),
   sz=38, bold=True, color=WHT, align=PP_ALIGN.LEFT)
tb(s, "A step-by-step guide\nfor newcomer families",
   Inches(0.25), Inches(3.8), Inches(4.3), Inches(1.0),
   sz=15, color=LG, italic=True, align=PP_ALIGN.LEFT)

topics = [
    ("01", "Why Filing Taxes Matters"),
    ("02", "Key Dates & Deadlines"),
    ("03", "Documents to Gather"),
    ("04", "CRA My Account — Setup"),
    ("05", "Benefits for Parents (Federal)"),
    ("06", "NL Provincial Benefits"),
    ("07", "What You Can Claim"),
    ("08", "Free Filing Platforms"),
    ("09", "Step-by-Step Filing"),
    ("10", "Common Mistakes & Tips"),
    ("11", "Free Help in NL"),
    ("12", "References"),
]

y = Inches(0.55)
col2_x = Inches(7.7)
for i, (num, topic) in enumerate(topics):
    if i < 6:
        lx = Inches(5.1)
        ty = y + i * Inches(1.05)
    else:
        lx = col2_x
        ty = y + (i - 6) * Inches(1.05)
    rect(s, lx, ty, Inches(0.55), Inches(0.55), A1)
    tb(s, num, lx, ty, Inches(0.55), Inches(0.55),
       sz=14, bold=True, color=WHT, align=PP_ALIGN.CENTER)
    tb(s, topic, lx + Inches(0.62), ty + Inches(0.08),
       Inches(2.3), Inches(0.45),
       sz=14, color=DARK, align=PP_ALIGN.LEFT)

logo(s)


# ══════════════════════════════════════════════════════════════════
# Helper: standard content slide
# ══════════════════════════════════════════════════════════════════
def content_slide(prs, title, subtitle, bullets,
                  panel_title, panel_items, panel_color=A1, notes=""):
    """
    Standard content slide:
    - LEFT: title + subtitle + bullets (18pt Tw Cen MT)
    - RIGHT: accent panel with key points
    - BOTTOM-RIGHT: logo
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, W, H, WHT)

    # Top accent stripe
    rect(s, 0, 0, W, Inches(0.12), A1)

    title_bar(s, title, subtitle, DARK)

    # Bullets on left
    tb_lines(s, bullets,
             Inches(0.65), Inches(1.45), Inches(6.0), Inches(5.8),
             sz=17, color=BLK)

    # Right panel
    right_panel(s, panel_title, panel_items, panel_color)

    logo(s)
    if notes:
        set_notes(s, notes)
    return s


# ══════════════════════════════════════════════════════════════════
# SLIDE 3 — WHY FILE TAXES
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Why File Taxes?",
    "Filing is required every year — even with zero income",
    [
        ("Benefits you receive:", True),
        "  \u2022  Canada Child Benefit (CCB) — up to $7,787/yr per child under 6",
        "  \u2022  GST/HST Credit — quarterly cash payments for families",
        "  \u2022  NL Child Benefit + NL Income Supplement",
        "  \u2022  Childcare Expense Deduction — reduces taxable income",
        ("Other reasons:", True),
        "  \u2022  Builds your tax history (needed for mortgage & sponsorship)",
        "  \u2022  Newcomers can receive retroactive CCB from arrival date",
        "  \u2022  $0 income = still file — benefits are tied to your return",
    ],
    "Key Numbers  \U0001f4b0",
    [
        "CCB: up to $7,787/yr per child < 6",
        "CCB: up to $6,570/yr per child 6-17",
        "GST Credit: ~$519/adult + $137/child",
        "NL Income Supplement: automatic",
        "Deadline: April 30, 2026",
    ], A2,
    notes="Emphasize: even families with no income MUST file to receive CCB and GST/HST benefits.\nRetroactive CCB: submit RC66 form as soon as you arrive in Canada.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 4 — KEY DATES
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Key Dates — 2025 Tax Year",
    "Tax year = Jan 1 to Dec 31, 2025  \u2022  Filing opens early 2026",
    [
        ("Feb 24, 2026", True),
        "  NETFILE opens — software accepts electronic returns",
        ("Mar 1, 2026", True),
        "  Last day to contribute to RRSP for the 2025 tax year",
        ("Apr 30, 2026 \u26a0\ufe0f", True),
        "  Filing deadline for MOST families — benefits stop if you miss this",
        ("Jun 15, 2026", True),
        "  Extended deadline for self-employed (balance owing still due Apr 30)",
        ("2–4 weeks after filing", True),
        "  Notice of Assessment (NOA) arrives in CRA My Account",
    ],
    "Mark Your Calendar \U0001f4c5",
    [
        "Feb 24 \u2192 NETFILE opens",
        "Mar 1  \u2192 RRSP deadline",
        "Apr 30 \u2192 Filing deadline \u26a0",
        "Jun 15 \u2192 Self-employed",
        "Ongoing \u2192 CCB monthly",
    ], WARN,
    notes="April 30 is the most critical date. Late filing can stop CCB and GST payments.\nSelf-employed: file by June 15 but pay any balance by April 30 to avoid interest.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 5 — DOCUMENTS TO GATHER
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Documents to Gather",
    "Collect these before you open the tax software",
    [
        ("From employers & banks:", True),
        "  \u2022  T4 — employment income, CPP/EI deductions",
        "  \u2022  T5 — interest and dividends from bank accounts",
        "  \u2022  T4A — pension, RESP withdrawals, other income",
        "  \u2022  T3 — mutual fund or investment distributions",
        ("Family receipts:", True),
        "  \u2022  Child care receipts (official, with provider SIN)",
        "  \u2022  Medical expenses (dental, prescriptions, vision)",
        "  \u2022  RC66 form (CCB application — submit when you arrive)",
        ("Identity documents:", True),
        "  \u2022  SIN for yourself, spouse, and all children",
        "  \u2022  Last year's Notice of Assessment (NOA)",
    ],
    "Quick Checklist \U0001f4cb",
    [
        "\u2610  T4 from employer(s)",
        "\u2610  T5, T4A, T3 slips",
        "\u2610  Childcare receipts",
        "\u2610  Medical receipts",
        "\u2610  SINs for all family members",
        "\u2610  Last NOA (if available)",
    ], A3,
    notes="T4 slips must be mailed by employers by the last day of February.\nEmployees can also see slips in CRA My Account mid-February using 'Auto-fill'.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 6 — CRA MY ACCOUNT (FIRST TIME)
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "CRA My Account — First Time",
    "my.cra-arc.gc.ca  \u2022  Free  \u2022  Secure  \u2022  Available 24/7",
    [
        ("Step 1:", True),
        "  Go to my.cra-arc.gc.ca \u2192 click 'CRA register'",
        ("Step 2:", True),
        "  Enter your SIN and date of birth",
        ("Step 3:", True),
        "  Enter your postal code and info from your last NOA",
        ("  \u26a0 First time ever filing?", True),
        "  File a paper return first \u2192 CRA mails you an access code",
        ("Step 4:", True),
        "  Create your CRA User ID and password",
        ("Step 5:", True),
        "  Set up Multi-Factor Authentication (MFA) — required",
    ],
    "What You'll Need \U0001f510",
    [
        "Social Insurance Number (SIN)",
        "Date of birth",
        "Current postal code",
        "Info from last tax return or NOA",
        "Email or phone for MFA",
    ], A2,
    notes="First-time filers who have NEVER filed in Canada:\nYou MUST file a paper return first. CRA will mail an access code. Use that code to register online.\nSave your CRA User ID and password securely — you'll need them every year.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 7 — ALREADY HAVE CRA ACCOUNT
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Already Have a CRA Account?",
    "Check and update these before you file",
    [
        ("Update your address:", True),
        "  Profile \u2192 Contact information",
        ("Update direct deposit:", True),
        "  Profile \u2192 Direct deposit \u2192 link your Canadian bank account",
        ("Check children are registered:", True),
        "  Benefits & credits \u2192 Canada Child Benefit",
        ("Check your RRSP room:", True),
        "  RRSP and savings \u2192 RRSP Deduction Limit Statement",
        ("Download last NOA:", True),
        "  Tax returns \u2192 Notice of Assessment \u2192 note Line 15000",
        ("Check CRA mail:", True),
        "  Mail \u2192 CRA mail — respond to any letters before filing",
    ],
    "In CRA My Account \U0001f4f1",
    [
        "\u2713  Address up to date",
        "\u2713  Direct deposit linked",
        "\u2713  All children registered",
        "\u2713  RRSP room checked",
        "\u2713  Last NOA downloaded",
        "\u2713  No outstanding letters",
    ], A4,
    notes="Tip: both spouses should update their CRA accounts and file at the same time.\nLinking files in the software ensures maximum family benefit calculations.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 8 — FEDERAL BENEFITS FOR PARENTS
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Federal Benefits for Parents",
    "These automatically calculate when you file — no separate application",
    [
        ("Canada Child Benefit (CCB):", True),
        "  Tax-free monthly payment — up to $7,787/yr per child under 6",
        ("Childcare Expense Deduction:", True),
        "  Daycare, babysitter, camps — up to $8,000 per child under 7",
        ("GST/HST Credit:", True),
        "  Quarterly payments — ~$519/adult + $137/child per year",
        ("Eligible Dependant Credit:", True),
        "  Single parents: reduces federal tax by ~$2,400",
        ("Disability Tax Credit (DTC):", True),
        "  Extra credits if a child has a physical or mental impairment",
        ("RRSP / RESP:", True),
        "  RESP: government adds 20% on first $2,500/yr = $500 free per child",
    ],
    "Claim This \U0001f9fe",
    [
        "CCB: up to $7,787/child < 6",
        "Childcare: up to $8,000/child",
        "GST: quarterly, tax-free",
        "RESP grant: $500/yr free",
        "All automatic when you file!",
    ], A1,
    notes="CCB Application: Submit RC66 form to CRA as soon as you arrive in Canada.\nChildcare expenses: ONLY the lower-income spouse can claim them.\nREG grant (CESG): Open an RESP account at your bank and contribute to get the 20% government grant.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 9 — NL PROVINCIAL BENEFITS
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "NL Provincial Benefits",
    "Filed on the same return — no separate provincial filing",
    [
        ("NL Child Benefit (NLCB):", True),
        "  Monthly tax-free payment for children under 18 — paid with CCB",
        ("NL Income Supplement:", True),
        "  For low/modest-income families — paid quarterly with GST",
        ("NL Seniors' Benefit:", True),
        "  Annual payment for low-income seniors 65+",
        ("NL Low Income Tax Reduction:", True),
        "  Reduces NL provincial tax — automatic on your NL428 form",
        ("NL Medical Expense Supplement:", True),
        "  Refundable credit if medical expenses are high relative to income",
        ("NL Basic Personal Amount:", True),
        "  $10,818 in 2025 — no NL tax on income up to this amount",
    ],
    "Newfoundland & Labrador \U0001f341",
    [
        "NLCB: monthly, automatic",
        "NL Income Supplement: quarterly",
        "No separate NL filing needed",
        "Must be NL resident on Dec 31",
        "All calculated in your return",
    ], A5,
    notes="You must be a resident of Newfoundland and Labrador on December 31, 2025 to claim NL provincial benefits.\nAll NL benefits are calculated automatically by tax software when you enter 'NL' as your province.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 10 — OTHER DEDUCTIONS & CREDITS
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "What Else Can You Claim?",
    "Common deductions and credits that reduce your taxes",
    [
        ("Medical Expenses:", True),
        "  Pool the whole family's receipts — claim amounts above 3% of income",
        ("RRSP Contributions:", True),
        "  18% of last year's income (max $31,560) — reduces taxable income",
        ("Moving Expenses:", True),
        "  Moved 40+ km closer to a new job? Claim truck, travel, temp housing",
        ("Home Buyers' Amount:", True),
        "  Bought your first home in 2025? $10,000 non-refundable credit",
        ("Tuition (T2202):", True),
        "  University or college courses — unused credits carry forward",
        ("Charitable Donations:", True),
        "  15% on first $200; 29% above — keep official receipts",
    ],
    "Don't Miss These \U0001f4a1",
    [
        "Medical: pool all family receipts",
        "RRSP: reduces income dollar-for-$",
        "Moving: 40+ km to new job",
        "First home: $10,000 credit",
        "Tuition: T2202 from school",
    ], A6,
    notes="Medical expenses: you can combine all family members' receipts into a single claim.\nMoving expenses require Form T1-M. Keep all receipts: moving truck, gas, hotels, first month's rent.\nRRSP room is shown in your CRA My Account and on last year's NOA.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 11 — CHOOSING A PLATFORM
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Choose a Filing Platform",
    "All options below are CRA NETFILE-certified — files go directly to CRA",
    [
        ("Wealthsimple Tax (simpletax.ca)", True),
        "  100% FREE for everyone \u2022 English & French \u2022 works on phone",
        ("TurboTax", True),
        "  Free for simple returns \u2022 ~$20-50 for families with multiple slips",
        ("H&R Block Online", True),
        "  Free basic \u2022 option to have a human review your return",
        ("StudioTax", True),
        "  Free desktop software \u2022 good for self-employed & rental income",
        ("CloudTax", True),
        "  Free simple \u2022 ~$29.99 complex \u2022 fully online",
        ("Paper / Mail", True),
        "  Free \u2022 download forms at canada.ca/taxes \u2022 mail to CRA",
    ],
    "\U0001f3c6  Our Recommendation",
    [
        "Wealthsimple Tax",
        "\u2192 Completely FREE",
        "\u2192 Works on phone/tablet",
        "\u2192 Auto-fills from CRA",
        "\u2192 English + French",
        "simpletax.ca",
    ], A2,
    notes="Wealthsimple Tax (formerly SimpleTax) is recommended for newcomers because it is free, bilingual, and works well on mobile devices.\n'Auto-fill my Return' in any software connects to your CRA My Account and downloads all slips automatically, reducing errors.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 12 — STEP-BY-STEP FILING
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Step-by-Step: Filing Your Return",
    "Using Wealthsimple Tax (simpletax.ca) — free, works on any device",
    [
        ("1.  Create a free account at simpletax.ca", True),
        ("2.  Start a 2025 return — select Newfoundland & Labrador", True),
        ("3.  Enter your personal info — SIN, marital status, children", True),
        ("4.  Auto-fill: connect to CRA My Account to import all slips", True),
        ("5.  Enter child care, medical, and other expenses", True),
        ("6.  Review: confirm CCB, GST, and NL benefit amounts", True),
        ("7.  NETFILE — click Submit. You receive a confirmation number", True),
        ("8.  Check CRA My Account in 2 weeks for your NOA", True),
    ],
    "After Filing \U0001f4ec",
    [
        "Save your confirmation number",
        "NOA arrives in 2–4 weeks",
        "Check direct deposit is set",
        "CCB starts next month",
        "GST credit: quarterly",
    ], A3,
    notes="Step 4 — Auto-fill: this is the most valuable feature. You authorize the software to log into your CRA account and pull all T4/T5/T4A slips. It takes about 2 minutes and eliminates most errors.\nStep 7 — NETFILE: you get a 6-digit confirmation number immediately. Screenshot it.\nStep 8 — NOA: if you have direct deposit set up, your refund arrives within 2 weeks.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 13 — TIMELINE (visual, keep as is but reformat header)
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, W, H, WHT)
rect(s, 0, 0, W, Inches(0.12), A1)   # top stripe

# Title
tb(s, "Tax Filing Journey — 2025",
   Inches(0.65), Inches(0.3), Inches(11.5), Inches(0.72),
   sz=30, bold=True, color=DARK, align=PP_ALIGN.LEFT)
rect(s, Inches(0.65), Inches(1.0), Inches(6.0), Inches(0.05), A1)
tb(s, "From the last day of the tax year to receiving your family benefits",
   Inches(0.65), Inches(1.05), Inches(11.5), Inches(0.36),
   sz=13, color=MGR, italic=True, align=PP_ALIGN.LEFT)

# Timeline backbone
TL_Y    = Inches(4.0)
TL_LEFT = Inches(0.75)
TL_W    = W - Inches(1.5)
LINE_H  = Inches(0.10)
rect(s, TL_LEFT, TL_Y, TL_W, LINE_H, A1)
rect(s, TL_LEFT + TL_W,             TL_Y - Inches(0.10), Inches(0.14), LINE_H + Inches(0.20), A1)
rect(s, TL_LEFT + TL_W + Inches(0.13), TL_Y - Inches(0.04), Inches(0.09), LINE_H + Inches(0.08), A1)

NODES = [
    ("📂", "Jan 1",    "Tax Year\nCloses",     True,  A2),
    ("📋", "Late Feb", "Slips\nArrive",         False, A1),
    ("🖥️", "Feb 24",  "NETFILE\nOpens",        True,  A3),
    ("🗓️", "Mar 1",   "RRSP\nDeadline",        False, DARK),
    ("📅", "Apr 30",  "Filing\nDeadline",      True,  WARN),
    ("✉️", "2–4 Wks", "Notice of\nAssessment", False, A5),
    ("💰", "Ongoing", "Benefits\nArrive!",     True,  A4),
]

NR     = Inches(0.62)
TICK_H = Inches(0.55)
xs = [TL_LEFT + (i / (len(NODES) - 1)) * TL_W for i in range(len(NODES))]

for i, ((icon, date, title, above, color), cx) in enumerate(zip(NODES, xs)):
    cy = TL_Y + LINE_H / 2
    halo = RGBColor(min(255, color[0]+80), min(255, color[1]+80), min(255, color[2]+80))
    gr = Inches(0.12)
    oval(s, cx-NR-gr, cy-NR-gr, (NR+gr)*2, (NR+gr)*2, halo)
    oval(s, cx-NR, cy-NR, NR*2, NR*2, color)
    tb(s, icon, cx-NR, cy-Inches(0.40), NR*2, Inches(0.72), sz=34, color=WHT)

    if above:
        rect(s, cx-Inches(0.04), cy-NR-TICK_H, Inches(0.08), TICK_H, color)
        tb(s, date, cx-Inches(1.3), cy-NR-TICK_H-Inches(0.42), Inches(2.6), Inches(0.40),
           sz=13, bold=True, color=color)
        tb(s, title, cx-Inches(1.3), cy-NR-TICK_H-Inches(0.42)-Inches(0.58), Inches(2.6), Inches(0.62),
           sz=18, bold=True, color=DARK)
    else:
        rect(s, cx-Inches(0.04), cy+NR, Inches(0.08), TICK_H, color)
        tb(s, date, cx-Inches(1.3), cy+NR+TICK_H+Inches(0.05), Inches(2.6), Inches(0.40),
           sz=13, bold=True, color=color)
        tb(s, title, cx-Inches(1.3), cy+NR+TICK_H+Inches(0.05)+Inches(0.42), Inches(2.6), Inches(0.62),
           sz=18, bold=True, color=DARK)

rect(s, 0, H-Inches(0.32), W, Inches(0.32), LG)
tb(s, "canada.ca/taxes   |   simpletax.ca   |   CRA: 1-800-959-8281",
   Inches(0.3), H-Inches(0.30), W-Inches(0.6), Inches(0.26),
   sz=10, color=MGR, align=PP_ALIGN.CENTER)
logo(s)

set_notes(s, """\
TIMELINE SPEAKER NOTES
Jan 1:  Tax year ends. Start gathering documents.
Late Feb:  T4/T5/T4A slips arrive by mail or in CRA My Account.
Feb 24:  NETFILE opens. Use free software (Wealthsimple Tax) to file.
Mar 1:  Last day to contribute to RRSP and claim deduction on 2025 return.
Apr 30:  FILING DEADLINE for most families. Late = benefits stop.
2-4 Wks:  Notice of Assessment arrives. Confirms refund/balance and benefit amounts.
Ongoing:  CCB monthly (around 20th), GST quarterly (Jan/Apr/Jul/Oct).\
""")


# ══════════════════════════════════════════════════════════════════
# SLIDE 14 — COMMON MISTAKES & TIPS
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Common Mistakes & Pro Tips",
    "Avoid these to protect your family benefits",
    [
        ("\u26a0  Not filing with $0 income — you MUST file to get benefits", False),
        ("\u26a0  Forgetting a child — each child needs to be registered", False),
        ("\u26a0  Wrong spouse claims childcare — only LOWER income can claim", False),
        ("\u26a0  Missing RC66 — submit it as soon as you arrive in Canada", False),
        ("\u26a0  Wrong province — select NL as your province on Dec 31", False),
        ("", False),
        ("\u2728  File with your spouse at the same time — maximizes benefits", False),
        ("\u2728  Use Auto-fill to avoid data entry errors", False),
        ("\u2728  CVITP offers FREE filing help for eligible families in NL", False),
    ],
    "Key Reminders \U0001f4cc",
    [
        "File even with $0 income",
        "Register all children (RC66)",
        "Lower spouse claims childcare",
        "CVITP = free help in NL",
        "Keep NOA every year",
    ], A2,
    notes="CVITP = Community Volunteer Income Tax Program. CRA trains volunteers to file returns for free for eligible individuals (income under threshold, simple returns).\nSearch for CVITP clinics in St. John's and Corner Brook at canada.ca/en/revenue-agency/services/tax/individuals/community-volunteer-income-tax-program.html")


# ══════════════════════════════════════════════════════════════════
# SLIDE 15 — FREE HELP IN NL
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Free Help & Resources in NL",
    "You are not alone — many free services are available",
    [
        ("CRA Community Volunteer Income Tax (CVITP):", True),
        "  Free filing clinics for newcomers & low-income families",
        ("Association for New Canadians (ANC) — St. John's:", True),
        "  Settlement services, tax help, employment  \u2022  (709) 722-9680",
        ("211 Newfoundland:", True),
        "  Dial 2-1-1  or  nl.211.ca — connects to local services",
        ("CRA Phone — Individual Tax:", True),
        "  1-800-959-8281  (Mon–Fri, 9am–5pm local time)",
        ("Wealthsimple Tax:", True),
        "  simpletax.ca — free software in English & French",
        ("Government of NL — Tax Programs:", True),
        "  gov.nl.ca/fin/tax-programs-incentives",
    ],
    "Contact Info \U0001f4de",
    [
        "CRA: 1-800-959-8281",
        "ANC NL: (709) 722-9680",
        "211 NL: Dial 2-1-1",
        "simpletax.ca (free)",
        "canada.ca/taxes",
    ], A5,
    notes="CVITP clinic locations change yearly. Check canada.ca/en/revenue-agency/services/tax/individuals/community-volunteer-income-tax-program.html for current locations in NL.\nANC (ancnl.ca) provides settlement services and often hosts tax workshops for newcomers.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 16 — CHECKLIST
# ══════════════════════════════════════════════════════════════════
content_slide(prs,
    "Your Filing Checklist",
    "Print this and check off each step — deadline: April 30, 2026",
    [
        ("\u2610  Gather T4, T5, T4A, T3 slips", False),
        ("\u2610  Collect child care receipts (official)", False),
        ("\u2610  Collect medical expense receipts", False),
        ("\u2610  Submit RC66 to CRA (if not done yet)", False),
        ("\u2610  Log into or create CRA My Account", False),
        ("\u2610  Update address and direct deposit in CRA", False),
        ("\u2610  Choose a NETFILE-certified platform", False),
        ("\u2610  Enter all slips — use Auto-fill if possible", False),
        ("\u2610  Claim all eligible credits and deductions", False),
        ("\u2610  NETFILE the return — save confirmation number", False),
        ("\u2610  Check NOA in CRA My Account after 2 weeks", False),
        ("\u2610  File spouse's return at the same time", False),
    ],
    "Deadline \u23f0",
    [
        "Apr 30, 2026 — most families",
        "Jun 15, 2026 — self-employed",
        "Mar 1, 2026 — RRSP last day",
        "File even with $0 income",
        "Benefits stop if you miss it!",
    ], WARN,
    notes="This checklist can be printed and given to participants as a handout.\nRemind attendees: filing the return is just one step — they also need to make sure direct deposit is set up in CRA My Account to receive benefits quickly.")


# ══════════════════════════════════════════════════════════════════
# SLIDE 17 — REFERENCES
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, W, H, WHT)
rect(s, 0, 0, W, Inches(0.12), A1)
title_bar(s, "References", "All sources are official Canadian government and community organization websites", DARK)

refs = [
    ("1",  "CRA — Newcomers to Canada",            "canada.ca/en/revenue-agency/campaigns/newcomers.html"),
    ("2",  "CRA — Canada Child Benefit",            "canada.ca/en/revenue-agency/services/child-family-benefits/canada-child-benefit-overview.html"),
    ("3",  "CRA — Childcare Expense Deduction",     "canada.ca/en/revenue-agency/services/tax/individuals/topics/about-your-tax-return/...line-21400.html"),
    ("4",  "CRA — CVITP Free Tax Clinics",          "canada.ca/en/revenue-agency/services/tax/individuals/community-volunteer-income-tax-program.html"),
    ("5",  "CRA — NETFILE Certified Software",      "canada.ca/en/revenue-agency/services/e-services/digital-services-individuals/netfile-overview/certified-software.html"),
    ("6",  "NL Gov — Tax Programs & Incentives",    "gov.nl.ca/fin/tax-programs-incentives/"),
    ("7",  "NL Gov — NL Child Benefit",             "gov.nl.ca/fin/tax-programs-incentives/personal/nl-child-benefit/"),
    ("8",  "CRA — Register for My Account",         "canada.ca/en/revenue-agency/services/e-services/digital-services-individuals/account-individuals.html"),
    ("9",  "CRA — GST/HST Credit",                  "canada.ca/en/revenue-agency/services/child-family-benefits/goods-services-tax-harmonized-sales-tax-gst-hst-credit.html"),
    ("10", "Association for New Canadians (ANC NL)","ancnl.ca"),
    ("11", "CRA — RC66 CCB Application Form",       "canada.ca/en/revenue-agency/services/forms-publications/forms/rc66.html"),
    ("12", "Wealthsimple Tax (free filing)",         "simpletax.ca"),
    ("13", "211 Newfoundland",                      "nl.211.ca"),
]

y = Inches(1.45)
rh = Inches(0.36)
for num, title, url in refs:
    rect(s, Inches(0.5), y, Inches(0.4), rh - Inches(0.04), A1)
    tb(s, num, Inches(0.5), y, Inches(0.4), rh - Inches(0.04),
       sz=10, bold=True, color=WHT, align=PP_ALIGN.CENTER)
    tb(s, title, Inches(1.0), y + Inches(0.04), Inches(4.2), rh - Inches(0.06),
       sz=11, bold=True, color=DARK)
    tb(s, url, Inches(5.4), y + Inches(0.04), Inches(7.6), rh - Inches(0.06),
       sz=10, color=MGR, italic=True)
    y += rh

logo(s)


# ══════════════════════════════════════════════════════════════════
# SLIDE 18 — QUESTIONS  (matches Tax Refunds closing slide style)
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, W, Inches(5.0), A1)
oval(s, -Inches(1), 0, W + Inches(2), Inches(5.0), WHT)
rect(s, 0, 0, W, Inches(4.4), A1)
rect(s, 0, 0, Inches(5.5), H, A2)

tb(s, "Questions?",
   Inches(0.4), Inches(0.8), Inches(4.7), Inches(2.2),
   sz=44, bold=True, color=WHT, align=PP_ALIGN.LEFT)
# Horizontal line under title
rect(s, Inches(0.5), Inches(3.8), Inches(4.3), Inches(0.06), WHT)

tb(s, "We are here to help.",
   Inches(0.4), Inches(4.0), Inches(4.7), Inches(0.5),
   sz=16, color=LG, italic=True)
tb(s, "CRA: 1-800-959-8281\nANC NL: (709) 722-9680\nDial 211 for local services",
   Inches(0.4), Inches(4.6), Inches(4.7), Inches(1.2),
   sz=14, color=LG)

if os.path.exists(IMG_Q):
    s.shapes.add_picture(IMG_Q, Inches(6.2), Inches(0.8), Inches(6.2), Inches(6.2))
logo(s)


# ══════════════════════════════════════════════════════════════════
# SLIDE 19 — THANK YOU  (matches Tax Refunds closing slide 15)
# ══════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, W, Inches(5.0), A1)
oval(s, -Inches(1), 0, W + Inches(2), Inches(5.0), WHT)
rect(s, 0, 0, W, Inches(4.4), A1)
rect(s, 0, 0, Inches(5.5), H, A2)

tb(s, "Thank YOU!",
   Inches(0.4), Inches(0.8), Inches(4.7), Inches(2.2),
   sz=44, bold=True, color=WHT, align=PP_ALIGN.LEFT)
rect(s, Inches(0.5), Inches(3.8), Inches(4.3), Inches(0.06), WHT)

tb(s, "Good luck with your 2025 tax return.",
   Inches(0.4), Inches(4.0), Inches(4.7), Inches(0.5),
   sz=15, color=LG, italic=True)
tb(s, "canada.ca/taxes\nsimpletax.ca (free filing)",
   Inches(0.4), Inches(4.6), Inches(4.7), Inches(0.9),
   sz=14, color=LG)
tb(s, "Prepared for Newcomer Families\nNewfoundland & Labrador, Canada",
   Inches(0.4), Inches(5.6), Inches(4.7), Inches(0.8),
   sz=12, color=LG, italic=True)

if os.path.exists(IMG_TY):
    s.shapes.add_picture(IMG_TY, Inches(6.5), Inches(2.6), Inches(5.5), Inches(5.0))
if os.path.exists(LOGO):
    s.shapes.add_picture(LOGO, Inches(7.5), Inches(1.1), Inches(3.5), Inches(1.6))
logo(s)


# ══════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════
out = r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL 2025 Tax.pptx"
prs.save(out)
print(f"Saved: {out}")
print(f"Total slides: {len(prs.slides)}")
