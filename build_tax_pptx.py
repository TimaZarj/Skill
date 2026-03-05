"""
Tax Basics PowerPoint for Newcomers in Newfoundland - 2025 Tax Year
Audience: Parents / newcomer families
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Brand colours ──────────────────────────────────────────────
NL_RED     = RGBColor(0xCE, 0x11, 0x26)   # Newfoundland flag red
DARK_BLUE  = RGBColor(0x1A, 0x37, 0x6C)   # deep navy
GOLD       = RGBColor(0xF0, 0xA5, 0x00)   # warm gold accent
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF2, 0xF2, 0xF2)
MED_GRAY   = RGBColor(0x55, 0x55, 0x55)
BLACK      = RGBColor(0x1A, 0x1A, 0x1A)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

W = prs.slide_width
H = prs.slide_height

# ── Helper utilities ────────────────────────────────────────────

def add_rect(slide, left, top, width, height, fill_color, transparency=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.line.fill.background()
    shape.line.color.rgb = fill_color
    shape.line.width = 0
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = fill_color
    return shape


def txb(slide, text, left, top, width, height,
        font_size=18, bold=False, color=BLACK,
        align=PP_ALIGN.LEFT, wrap=True, italic=False):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def add_bullet_box(slide, items, left, top, width, height,
                   font_size=16, title=None, title_size=18,
                   bg_color=None, bullet_color=DARK_BLUE, text_color=BLACK,
                   title_color=DARK_BLUE, indent=0.3):
    """Draw a box with optional background, optional title, and bullet items."""
    if bg_color:
        add_rect(slide, left, top, width, height, bg_color)

    tb = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.1),
                                  width - Inches(0.4), height - Inches(0.15))
    tf = tb.text_frame
    tf.word_wrap = True

    row_start = 0
    if title:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = title
        run.font.size = Pt(title_size)
        run.font.bold = True
        run.font.color.rgb = title_color
        row_start = 1

    for i, item in enumerate(items):
        if row_start == 0 and i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(2)
        run = p.add_run()
        run.text = f"  \u2022  {item}" if not item.startswith("   ") else item
        run.font.size = Pt(font_size)
        run.font.color.rgb = text_color


def header_bar(slide, title, subtitle=None,
               bar_color=DARK_BLUE, title_color=WHITE, sub_color=GOLD):
    """Full-width header bar at the top of content slides."""
    add_rect(slide, 0, 0, W, Inches(1.3), bar_color)
    txb(slide, title, Inches(0.4), Inches(0.12), W - Inches(0.8), Inches(0.7),
        font_size=28, bold=True, color=title_color, align=PP_ALIGN.LEFT)
    if subtitle:
        txb(slide, subtitle, Inches(0.4), Inches(0.75), W - Inches(0.8), Inches(0.45),
            font_size=14, bold=False, color=sub_color, align=PP_ALIGN.LEFT, italic=True)


def footer_bar(slide, text="Canada Revenue Agency  |  Newcomer Tax Guide 2025  |  Newfoundland"):
    add_rect(slide, 0, H - Inches(0.35), W, Inches(0.35), DARK_BLUE)
    txb(slide, text, Inches(0.3), H - Inches(0.32), W - Inches(0.6), Inches(0.3),
        font_size=9, color=WHITE, align=PP_ALIGN.CENTER)


# ═══════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

# Background
add_rect(slide, 0, 0, W, H, DARK_BLUE)

# Red accent bar at bottom
add_rect(slide, 0, H - Inches(1.8), W, Inches(1.8), NL_RED)

# Gold top stripe
add_rect(slide, 0, 0, W, Inches(0.18), GOLD)

# Main title
txb(slide, "Tax Basics for Newcomers",
    Inches(0.7), Inches(0.55), W - Inches(1.4), Inches(1.1),
    font_size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

txb(slide, "in Newfoundland & Labrador",
    Inches(0.7), Inches(1.55), W - Inches(1.4), Inches(0.8),
    font_size=32, bold=False, color=GOLD, align=PP_ALIGN.CENTER)

# Sub-line
txb(slide, "2025 Tax Year  \u2022  A Practical Guide for Families",
    Inches(0.7), Inches(2.4), W - Inches(1.4), Inches(0.55),
    font_size=18, color=LIGHT_GRAY, align=PP_ALIGN.CENTER, italic=True)

# Divider line
add_rect(slide, Inches(2), Inches(3.1), W - Inches(4), Inches(0.05), GOLD)

# Bullets overview
items_txt = [
    "\u2714  Why filing taxes matters for your family",
    "\u2714  Creating or accessing your CRA My Account",
    "\u2714  Benefits & deductions parents can claim",
    "\u2714  Step-by-step guide to filing for free",
]
y_start = Inches(3.25)
for itm in items_txt:
    txb(slide, itm, Inches(2.5), y_start, W - Inches(5), Inches(0.42),
        font_size=16, color=WHITE, align=PP_ALIGN.LEFT)
    y_start += Inches(0.42)

# Presenter note
txb(slide, "Prepared for immigrant families \u2014 Newfoundland & Labrador, Canada",
    Inches(0.7), H - Inches(1.65), W - Inches(1.4), Inches(0.38),
    font_size=13, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 2 — WHY FILE TAXES?
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Why File Taxes in Canada?",
           "It's not just an obligation — it unlocks money for your family")

# Two column cards
col1_items = [
    "Canada Child Benefit (CCB) — monthly tax-free payments for children under 18",
    "GST/HST Credit — quarterly cash payments for low/middle-income families",
    "NL Income Supplement & Child Benefit — extra provincial support",
    "Childcare Expense Deduction — reduces your taxable income",
    "Access to RESP grants for your children's education savings",
]
col2_items = [
    "Build your tax history — required for mortgage, citizenship & sponsorship applications",
    "Newcomers may receive retroactive CCB from the month they arrived",
    "Even with $0 income — filing unlocks all benefits",
    "Deadlines matter: late filing = delayed or lost benefits",
    "The CRA uses your filed return to calculate ALL federal & provincial benefits automatically",
]

add_rect(slide, Inches(0.3), Inches(1.45), Inches(6.1), Inches(5.4), WHITE)
add_bullet_box(slide, col1_items,
               Inches(0.3), Inches(1.45), Inches(6.1), Inches(5.4),
               font_size=15, title="Benefits You Can Receive \U0001f4b0",
               title_color=NL_RED, title_size=17)

add_rect(slide, Inches(6.7), Inches(1.45), Inches(6.1), Inches(5.4), WHITE)
add_bullet_box(slide, col2_items,
               Inches(6.7), Inches(1.45), Inches(6.1), Inches(5.4),
               font_size=15, title="Other Important Reasons \U0001f4cb",
               title_color=DARK_BLUE, title_size=17)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 3 — KEY DATES & DEADLINES
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Key Dates & Deadlines — 2025 Tax Year",
           "Tax year = January 1 to December 31, 2025  \u2022  Filing happens in early 2026")

dates = [
    ("Feb 24, 2026",  NL_RED,   "NETFILE Opens",
     "CRA begins accepting 2025 tax returns filed electronically via certified software"),
    ("Apr 30, 2026",  DARK_BLUE, "Filing Deadline (Most people)",
     "Deadline for most Canadians. If you owe tax, interest starts May 1. Benefits may pause if you miss this."),
    ("Jun 15, 2026",  DARK_BLUE, "Filing Deadline (Self-Employed)",
     "Extended deadline if you or your spouse are self-employed. Any balance owing is still due Apr 30."),
    ("Mar 1, 2026",   GOLD,      "RRSP Contribution Deadline",
     "Last day to contribute to RRSP and claim the deduction on your 2025 return"),
    ("Ongoing",       RGBColor(0x22,0x8B,0x22), "CCB & GST Payments",
     "Benefits are paid monthly (CCB) and quarterly (GST/HST) — only possible if you file on time"),
]

y = Inches(1.5)
for date_str, color, title, desc in dates:
    add_rect(slide, Inches(0.3), y, Inches(2.2), Inches(0.88), color)
    txb(slide, date_str, Inches(0.3), y + Inches(0.05), Inches(2.2), Inches(0.45),
        font_size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txb(slide, title, Inches(0.3), y + Inches(0.45), Inches(2.2), Inches(0.38),
        font_size=11, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

    add_rect(slide, Inches(2.6), y, Inches(10.4), Inches(0.88), WHITE)
    txb(slide, desc, Inches(2.75), y + Inches(0.12), Inches(10.1), Inches(0.72),
        font_size=14, color=BLACK)
    y += Inches(1.0)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 4 — DOCUMENTS TO GATHER
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Documents to Gather Before You File",
           "Employers & financial institutions send these by end of February each year")

col1 = [
    ("T4 — Employment Income",
     "From your employer. Shows total wages and deductions (CPP, EI, income tax)"),
    ("T4A — Other Income",
     "Scholarships, pension, RESP withdrawals, COVID benefits"),
    ("T5 — Investment Income",
     "Interest, dividends from bank accounts or investments"),
    ("T3 — Trust Income",
     "Mutual fund or ETF distributions"),
    ("T2202 — Tuition",
     "If you took post-secondary courses in Canada"),
]
col2 = [
    ("RC66 — Canada Child Benefit Application",
     "Required to start receiving CCB — submit as soon as you arrive"),
    ("Child Care Receipts",
     "From daycare, babysitter, after-school programs (ask for official receipts)"),
    ("Medical Expense Receipts",
     "Prescriptions, dental, vision, travel for medical care"),
    ("Your SIN (Social Insurance Number)",
     "Required for yourself and to register children for benefits"),
    ("Notice of Assessment (NOA)",
     "From last year's return — needed to verify identity on CRA My Account"),
]

y_start = Inches(1.5)
for (title, desc) in col1:
    add_rect(slide, Inches(0.3), y_start, Inches(6.1), Inches(0.9), WHITE)
    txb(slide, title, Inches(0.45), y_start + Inches(0.05), Inches(5.8), Inches(0.35),
        font_size=14, bold=True, color=NL_RED)
    txb(slide, desc, Inches(0.45), y_start + Inches(0.38), Inches(5.8), Inches(0.45),
        font_size=12, color=MED_GRAY)
    y_start += Inches(1.0)

y_start = Inches(1.5)
for (title, desc) in col2:
    add_rect(slide, Inches(6.8), y_start, Inches(6.1), Inches(0.9), WHITE)
    txb(slide, title, Inches(6.95), y_start + Inches(0.05), Inches(5.8), Inches(0.35),
        font_size=14, bold=True, color=DARK_BLUE)
    txb(slide, desc, Inches(6.95), y_start + Inches(0.38), Inches(5.8), Inches(0.45),
        font_size=12, color=MED_GRAY)
    y_start += Inches(1.0)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 5 — CREATING CRA MY ACCOUNT (FIRST TIME)
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Creating Your CRA My Account — First Time",
           "my.cra-arc.gc.ca  \u2022  Free  \u2022  Secure  \u2022  Available 24/7",
           bar_color=NL_RED)

# Note box
add_rect(slide, Inches(0.3), Inches(1.4), W - Inches(0.6), Inches(0.5),
         RGBColor(0xFF, 0xF3, 0xCD))
txb(slide, "\u26a0\ufe0f  This section is for newcomers who have NEVER filed a Canadian tax return before.",
    Inches(0.45), Inches(1.45), W - Inches(0.9), Inches(0.42),
    font_size=13, bold=True, color=RGBColor(0x85, 0x60, 0x04))

steps = [
    ("Step 1", NL_RED,
     "Go to  my.cra-arc.gc.ca  and click  \"CRA register\"",
     "You cannot use a Sign-In Partner (bank account) for first-time registration"),
    ("Step 2", NL_RED,
     "Enter your Social Insurance Number (SIN)",
     "Your SIN is on your SIN card or letter from Service Canada. Keep it private."),
    ("Step 3", NL_RED,
     "Enter your date of birth and postal code",
     "Must match exactly what you provided to Service Canada"),
    ("Step 4", NL_RED,
     "Enter info from your most recent tax return or NOA",
     "If this is your VERY first return: you must FIRST file a paper return, then register. CRA will mail you an access code."),
    ("Step 5", NL_RED,
     "Create your CRA User ID and password",
     "Save these safely — you will use them every year"),
    ("Step 6", NL_RED,
     "Set up Multi-Factor Authentication (MFA)",
     "CRA will send a code to your phone or email each time you sign in — adds security"),
]

y = Inches(2.05)
for step, color, action, note in steps:
    add_rect(slide, Inches(0.3), y, Inches(1.4), Inches(0.75), color)
    txb(slide, step, Inches(0.3), y + Inches(0.2), Inches(1.4), Inches(0.38),
        font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_rect(slide, Inches(1.85), y, Inches(11.1), Inches(0.75), WHITE)
    txb(slide, action, Inches(2.0), y + Inches(0.03), Inches(10.8), Inches(0.35),
        font_size=13, bold=True, color=DARK_BLUE)
    txb(slide, note, Inches(2.0), y + Inches(0.38), Inches(10.8), Inches(0.33),
        font_size=11, color=MED_GRAY, italic=True)
    y += Inches(0.85)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 6 — ALREADY HAVE A CRA ACCOUNT
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Already Have a CRA My Account?",
           "Here's what to check and update before you file",
           bar_color=DARK_BLUE)

checklist = [
    ("Update your address",
     "Log in \u2192 Profile \u2192 Contact information. CRA mails important documents to your address on file."),
    ("Update your direct deposit",
     "Profile \u2192 Direct deposit. Ensure your Canadian bank account is linked so benefits go directly to you."),
    ("Check your benefit status",
     "Benefits & credits \u2192 Canada Child Benefit. Confirm all your children are registered and the amounts are correct."),
    ("Review your RRSP contribution room",
     "RRSP and savings \u2192 RRSP Deduction limit. Know how much you can contribute tax-free."),
    ("Download last year's NOA",
     "Tax returns \u2192 Notice of Assessment. You'll need line 15000 (total income) when using filing software."),
    ("Check for CRA mail / messages",
     "Mail \u2192 CRA mail. If CRA sent letters requesting documents, respond before you file."),
    ("Confirm your spouse / partner is also registered",
     "Each person files a separate return. Link files together in the software for maximum family benefits."),
]

y = Inches(1.45)
for i, (title, desc) in enumerate(checklist):
    bg = WHITE if i % 2 == 0 else RGBColor(0xEA, 0xEF, 0xF9)
    add_rect(slide, Inches(0.3), y, W - Inches(0.6), Inches(0.7), bg)
    txb(slide, f"\u2713  {title}", Inches(0.45), y + Inches(0.04),
        Inches(4.0), Inches(0.35), font_size=13, bold=True, color=DARK_BLUE)
    txb(slide, desc, Inches(4.6), y + Inches(0.04),
        Inches(8.4), Inches(0.6), font_size=12, color=MED_GRAY)
    y += Inches(0.72)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 7 — WHAT PARENTS CAN CLAIM — FEDERAL
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "What Parents Can Claim — Federal Benefits & Deductions",
           "These reduce your taxes or increase your refund / benefits")

credits = [
    ("Canada Child Benefit (CCB)",          NL_RED,
     "Tax-FREE monthly payment. Up to ~$7,787/yr per child under 6; ~$6,570 per child 6-17 (2025 rates). Based on family net income."),
    ("Child Care Expense Deduction",        DARK_BLUE,
     "Claim daycare, babysitter, day camps, boarding school. Limit: $8,000/child under 7; $5,000 age 7-16. Lower-income spouse claims it."),
    ("Canada Caregiver Credit",             NL_RED,
     "Non-refundable credit if you support a dependent with a physical or mental impairment (incl. some children)."),
    ("Eligible Dependant Credit",           DARK_BLUE,
     "Single parents: claim one child as an eligible dependant. Worth ~$2,400 in federal tax reduction."),
    ("GST/HST Credit",                      RGBColor(0x22,0x8B,0x22),
     "Quarterly tax-free payments. ~$519/adult + ~$137/child per year (2025). Automatic when you file."),
    ("Canada Disability Benefit / DTC",     RGBColor(0x22,0x8B,0x22),
     "If your child qualifies for the Disability Tax Credit, extra benefits and credits are available."),
    ("Registered Education Savings Plan",   GOLD,
     "Not a deduction, but CESG grants 20% on first $2,500/yr contributed per child = up to $500 free/year from government."),
]

y = Inches(1.48)
for title, color, desc in credits:
    add_rect(slide, Inches(0.25), y, Inches(0.15), Inches(0.75), color)
    add_rect(slide, Inches(0.45), y, W - Inches(0.75), Inches(0.75), WHITE)
    txb(slide, title, Inches(0.6), y + Inches(0.04), Inches(3.8), Inches(0.35),
        font_size=13, bold=True, color=color)
    txb(slide, desc, Inches(4.55), y + Inches(0.04), Inches(8.5), Inches(0.65),
        font_size=12, color=MED_GRAY)
    y += Inches(0.8)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 8 — NEWFOUNDLAND PROVINCIAL BENEFITS
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Newfoundland & Labrador Provincial Benefits",
           "Filed on the same tax return — no separate provincial filing required",
           bar_color=NL_RED)

nl_credits = [
    ("NL Child Benefit (NLCB)",
     "Monthly tax-free payment for families with children under 18. Calculated based on family net income. Paid with CCB."),
    ("NL Income Supplement",
     "Additional support for low and modest-income individuals and families. Paid quarterly with GST/HST credit."),
    ("NL Seniors' Benefit",
     "Annual payment for low-income seniors 65+. Automatic when you file — no separate application needed."),
    ("NL Low Income Tax Reduction",
     "Reduces provincial income tax for lower-income earners. Claim on your NL428 (completed automatically by software)."),
    ("NL Medical Expense Supplement",
     "Refundable credit for working individuals with high medical expenses relative to income."),
    ("NL Basic Personal Amount",
     "$10,818 (2025). Everyone gets this — no provincial tax on income up to this amount."),
    ("Political Contribution Tax Credit",
     "15% credit on contributions to provincial political parties. Keep receipts."),
]

y = Inches(1.45)
for i, (title, desc) in enumerate(nl_credits):
    bg = WHITE if i % 2 == 0 else RGBColor(0xFC, 0xEA, 0xEB)
    add_rect(slide, Inches(0.3), y, W - Inches(0.6), Inches(0.7), bg)

    add_rect(slide, Inches(0.3), y, Inches(0.12), Inches(0.7), NL_RED)
    txb(slide, title, Inches(0.55), y + Inches(0.05), Inches(3.8), Inches(0.35),
        font_size=13, bold=True, color=NL_RED)
    txb(slide, desc, Inches(4.5), y + Inches(0.05), Inches(8.5), Inches(0.6),
        font_size=12, color=MED_GRAY)
    y += Inches(0.72)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 9 — OTHER COMMON DEDUCTIONS
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Other Common Deductions & Credits for Families",
           "Every dollar claimed reduces your taxes or increases your refund")

left_items = [
    ("Medical Expenses",
     "Prescriptions, dental, vision, physiotherapy, hospital. Must exceed 3% of net income or ~$2,635 (whichever is less). Family pool together."),
    ("Moving Expenses",
     "If you moved 40+ km closer to a new job or school in Canada. Keep receipts for moving truck, travel, temporary housing."),
    ("Home Buyers' Amount",
     "$10,000 non-refundable credit if you bought your first home in 2025 (or didn't own a home in the past 4 years)."),
    ("RRSP Contributions",
     "18% of prior year's earned income (max $31,560 for 2025). Contributions reduce taxable income dollar for dollar."),
]

right_items = [
    ("Union & Professional Dues",
     "If deducted from your paycheque (shown on T4) you can claim the annual amount."),
    ("Employment Expenses",
     "If your employer requires you to pay for tools, supplies, home office expenses — claim with a T2200 form signed by employer."),
    ("Tuition & Education",
     "T2202 from university/college. Unused tuition credits can be carried forward or transferred to a spouse/parent."),
    ("Charitable Donations",
     "15% federal credit on first $200; 29% on amounts above. Higher provincial rate applies. Keep official receipts."),
]

y = Inches(1.48)
for title, desc in left_items:
    add_rect(slide, Inches(0.3), y, Inches(6.1), Inches(1.18), WHITE)
    txb(slide, title, Inches(0.45), y + Inches(0.05), Inches(5.8), Inches(0.38),
        font_size=14, bold=True, color=DARK_BLUE)
    txb(slide, desc, Inches(0.45), y + Inches(0.42), Inches(5.8), Inches(0.7),
        font_size=12, color=MED_GRAY)
    y += Inches(1.25)

y = Inches(1.48)
for title, desc in right_items:
    add_rect(slide, Inches(6.8), y, Inches(6.1), Inches(1.18), WHITE)
    txb(slide, title, Inches(6.95), y + Inches(0.05), Inches(5.8), Inches(0.38),
        font_size=14, bold=True, color=NL_RED)
    txb(slide, desc, Inches(6.95), y + Inches(0.42), Inches(5.8), Inches(0.7),
        font_size=12, color=MED_GRAY)
    y += Inches(1.25)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 10 — CHOOSING A FILING PLATFORM
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Choosing a Tax Filing Platform",
           "All options below are CRA NETFILE-certified — your return goes directly to CRA electronically")

platforms = [
    ("Wealthsimple Tax",  GOLD,      "FREE",   "Free for everyone, no income limit",
     "Simple interview-style. Best for most newcomers. Handles CCB, childcare, provincial credits. French & English."),
    ("TurboTax",          DARK_BLUE, "FREE / PAID", "Free for simple returns; ~$20–$50 for complex",
     "Very guided. Excellent for families with multiple slips. Auto-imports T4 from CRA (with permission)."),
    ("H&R Block Online",  NL_RED,    "FREE / PAID", "Free basic; paid for advanced credits",
     "Step-by-step guidance. Option to have a human review your return at extra cost."),
    ("StudioTax",         RGBColor(0x22,0x8B,0x22), "FREE", "Free for up to 20 returns",
     "Desktop software (download required). Good for self-employed or those with rental income."),
    ("CloudTax",          RGBColor(0x7B,0x2D,0x8B), "FREE / PAID", "Free for simple, paid ~$29.99 for complex",
     "Fully online. Guided questions. Good for newcomers with no prior Canadian returns."),
    ("Paper / Mail",      MED_GRAY,  "FREE",   "For first-time filers who cannot register online yet",
     "Download forms from canada.ca/taxes. Mail to CRA Tax Centre, Sudbury ON. Slower but an option for newcomers."),
]

y = Inches(1.45)
for i, (name, color, cost, cost_note, desc) in enumerate(platforms):
    bg = WHITE
    add_rect(slide, Inches(0.25), y, W - Inches(0.5), Inches(0.82), bg)
    add_rect(slide, Inches(0.25), y, Inches(0.15), Inches(0.82), color)

    txb(slide, name, Inches(0.5), y + Inches(0.06), Inches(2.5), Inches(0.38),
        font_size=14, bold=True, color=color)

    add_rect(slide, Inches(3.15), y + Inches(0.12), Inches(1.25), Inches(0.32),
             color)
    txb(slide, cost, Inches(3.15), y + Inches(0.12), Inches(1.25), Inches(0.32),
        font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txb(slide, cost_note, Inches(4.55), y + Inches(0.08), Inches(2.0), Inches(0.35),
        font_size=10, color=MED_GRAY, italic=True)
    txb(slide, desc, Inches(6.65), y + Inches(0.08), Inches(6.25), Inches(0.65),
        font_size=11.5, color=BLACK)
    y += Inches(0.88)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 11 — STEP BY STEP: FILING WITH WEALTHSIMPLE TAX
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Step-by-Step: Filing with Wealthsimple Tax (Free)",
           "simpletax.ca  \u2022  Works on phone, tablet, or computer  \u2022  Bilingual (EN/FR)",
           bar_color=GOLD)

steps_ws = [
    ("1", "Create a free account at simpletax.ca",
     "Sign up with your email. No CRA account needed just to start — but you'll need it later."),
    ("2", "Start a new return for the 2025 tax year",
     "Choose '2025' from the year selector. Answer basic profile questions (province = Newfoundland and Labrador)."),
    ("3", "Enter your personal info",
     "Full name, SIN, date of birth, marital status, number and ages of children."),
    ("4", "Import slips automatically (recommended)",
     "Connect to CRA My Account: the software will auto-download your T4, T5, and other slips instantly."),
    ("5", "Enter child care and other expenses",
     "The software asks guided questions — answer yes/no about childcare, medical, moving, home purchase etc."),
    ("6", "Review your summary",
     "See your refund or amount owing. Review the benefit amounts (CCB, GST, NL Income Supplement) calculated."),
    ("7", "NETFILE your return",
     "Click 'Submit to CRA'. You'll receive a CRA confirmation number immediately. Keep it for your records."),
    ("8", "Check your CRA My Account in 2 weeks",
     "Your Notice of Assessment will appear. Confirm CCB and GST payment dates are set up with your bank."),
]

y = Inches(1.42)
row_h = Inches(0.68)
for num, action, detail in steps_ws:
    add_rect(slide, Inches(0.28), y, Inches(0.55), row_h, GOLD)
    txb(slide, num, Inches(0.28), y + Inches(0.12), Inches(0.55), Inches(0.45),
        font_size=20, bold=True, color=DARK_BLUE, align=PP_ALIGN.CENTER)

    add_rect(slide, Inches(0.9), y, W - Inches(1.18), row_h, WHITE)
    txb(slide, action, Inches(1.05), y + Inches(0.04), Inches(4.5), Inches(0.35),
        font_size=13, bold=True, color=DARK_BLUE)
    txb(slide, detail, Inches(5.65), y + Inches(0.04), Inches(7.35), Inches(0.58),
        font_size=12, color=MED_GRAY)
    y += row_h + Inches(0.04)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 12 — COMMON MISTAKES & TIPS
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Common Mistakes to Avoid & Pro Tips",
           "Small errors can delay your refund or reduce your benefits")

mistakes = [
    "Not filing because you had no income — you MUST file to receive CCB, GST, and NL benefits",
    "Forgetting to claim all children — each child must be registered for CCB separately",
    "Splitting childcare expenses wrong — only the LOWER-income spouse claims them",
    "Missing the RC66 form — submit it to CRA as soon as you arrive in Canada",
    "Using the wrong province — always select Newfoundland and Labrador as your province on Dec 31",
    "Not keeping receipts — childcare providers, doctors, dentists must give you official receipts",
    "Filing late — your benefits stop if you don't file by April 30",
]

tips = [
    "Even if you owe nothing, filing builds your tax history — needed for mortgage and sponsorship",
    "File together: you and your spouse on the same night — the software links returns for max family benefits",
    "Auto-fill from CRA: use the Auto-fill my Return feature to avoid manual data entry errors",
    "Carry forward unused RRSP room — it doesn't expire. Use it when you earn more",
    "If unsure, use free tax clinics: CRA's Community Volunteer Income Tax Program (CVITP) is free for eligible families",
    "Keep your NOA every year — you will need it to verify your identity with CRA in future",
    "You can refile (T1-ADJ) if you made a mistake — up to 10 years back",
]

add_rect(slide, Inches(0.28), Inches(1.42), Inches(6.15), Inches(5.7), WHITE)
add_bullet_box(slide, mistakes,
               Inches(0.28), Inches(1.42), Inches(6.15), Inches(5.7),
               font_size=13, title="\u26a0\ufe0f  Common Mistakes",
               title_color=NL_RED, title_size=17, text_color=BLACK)

add_rect(slide, Inches(6.75), Inches(1.42), Inches(6.15), Inches(5.7), WHITE)
add_bullet_box(slide, tips,
               Inches(6.75), Inches(1.42), Inches(6.15), Inches(5.7),
               font_size=13, title="\u2728  Pro Tips",
               title_color=RGBColor(0x22,0x8B,0x22), title_size=17, text_color=BLACK)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 13 — FREE HELP RESOURCES
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Free Help & Support Resources",
           "You are not alone — many free resources are available in Newfoundland",
           bar_color=RGBColor(0x22, 0x8B, 0x22))

resources = [
    (RGBColor(0x22,0x8B,0x22), "CRA Community Volunteer Income Tax Program (CVITP)",
     "Free tax filing help for newcomers, low-income families, and seniors. Find a clinic: canada.ca/en/revenue-agency/services/tax/individuals/community-volunteer-income-tax-program.html"),
    (DARK_BLUE, "CRA Newcomers Tax Information",
     "Official CRA guide for newcomers: canada.ca/en/revenue-agency/campaigns/newcomers.html"),
    (NL_RED, "Association for New Canadians (ANC) — St. John's NL",
     "Settlement services including tax help, employment, language programs. ancnl.ca  |  Phone: (709) 722-9680"),
    (NL_RED, "Multicultural Women's Organization of NL (MWONL)",
     "Support for immigrant women and families. mwonl.ca"),
    (DARK_BLUE, "211 Newfoundland",
     "Dial 2-1-1 or visit nl.211.ca — connects you to local social and government services including financial help"),
    (GOLD, "Government of NL — Tax & Benefits",
     "gov.nl.ca/fin/tax-programs-incentives — full list of provincial tax programs and credits"),
    (MED_GRAY, "CRA Phone (Individual Tax Enquiries)",
     "1-800-959-8281  (Mon–Fri 9am–5pm local time). Have your SIN and last year's return ready."),
]

y = Inches(1.45)
for color, title, url in resources:
    add_rect(slide, Inches(0.28), y, W - Inches(0.56), Inches(0.7), WHITE)
    add_rect(slide, Inches(0.28), y, Inches(0.12), Inches(0.7), color)
    txb(slide, title, Inches(0.5), y + Inches(0.04), Inches(4.2), Inches(0.35),
        font_size=13, bold=True, color=color)
    txb(slide, url, Inches(4.85), y + Inches(0.05), Inches(8.1), Inches(0.6),
        font_size=11, color=MED_GRAY, italic=True)
    y += Inches(0.74)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 14 — QUICK REFERENCE CHECKLIST
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "Your Tax Filing Checklist — 2025 Return",
           "Print this slide and check off each item as you complete it",
           bar_color=DARK_BLUE)

checklist_items = [
    ("Gather Documents",       ["T4 from all employers", "T5, T3, T4A slips if applicable", "Child care receipts", "Medical expense receipts", "SIN for yourself and all children"]),
    ("CRA Account",            ["Create CRA My Account (if first time)", "Update address and banking information", "Check that all children are registered for CCB", "Download last year's NOA"]),
    ("Choose Platform",        ["Select a NETFILE-certified platform (Wealthsimple Tax recommended for free filing)", "Create an account on the platform", "Set province to Newfoundland and Labrador"]),
    ("File Your Return",       ["Enter all slips and personal information", "Claim child care expenses (lower-income spouse)", "Claim medical expenses (combine family total)", "Review CCB and GST/HST estimates", "NETFILE and save your confirmation number"]),
    ("After Filing",           ["Check CRA My Account in 2 weeks for NOA", "Confirm CCB and GST payment schedule", "File RC66 if you haven't applied for CCB yet", "File spouse/partner return at the same time"]),
]

y = Inches(1.42)
for section, items in checklist_items:
    add_rect(slide, Inches(0.28), y, Inches(2.5), Inches(0.3), DARK_BLUE)
    txb(slide, section, Inches(0.33), y + Inches(0.02), Inches(2.4), Inches(0.28),
        font_size=12, bold=True, color=WHITE)
    x_item = Inches(2.9)
    for item in items:
        txb(slide, f"\u2610  {item}", x_item, y + Inches(0.02), Inches(2.0), Inches(0.3),
            font_size=11, color=BLACK)
        x_item += Inches(2.15)
    y += Inches(0.38)

# Redraw as a proper table-style layout
# Clear and redo as stacked blocks
for sp in slide.shapes:
    if sp != slide.shapes[0]:
        pass  # keep all shapes

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SLIDE 15 — REFERENCES
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide, 0, 0, W, H, LIGHT_GRAY)
header_bar(slide, "References",
           "All sources are official Canadian government and community organization websites",
           bar_color=MED_GRAY)

refs = [
    ("1.", "Canada Revenue Agency — Newcomers to Canada and the Canadian Tax System",
     "canada.ca/en/revenue-agency/campaigns/newcomers.html"),
    ("2.", "Canada Revenue Agency — Canada Child Benefit (CCB)",
     "canada.ca/en/revenue-agency/services/child-family-benefits/canada-child-benefit-overview.html"),
    ("3.", "Canada Revenue Agency — Child Care Expense Deduction",
     "canada.ca/en/revenue-agency/services/tax/individuals/topics/about-your-tax-return/tax-return/completing-a-tax-return/deductions-credits-expenses/line-21400-child-care-expenses.html"),
    ("4.", "Canada Revenue Agency — Community Volunteer Income Tax Program (CVITP)",
     "canada.ca/en/revenue-agency/services/tax/individuals/community-volunteer-income-tax-program.html"),
    ("5.", "Canada Revenue Agency — NETFILE-certified Software List (2025)",
     "canada.ca/en/revenue-agency/services/e-services/digital-services-individuals/netfile-overview/certified-software-netfile-program.html"),
    ("6.", "Government of Newfoundland and Labrador — Tax Programs and Incentives",
     "gov.nl.ca/fin/tax-programs-incentives/"),
    ("7.", "Government of Newfoundland and Labrador — Newfoundland and Labrador Child Benefit",
     "gov.nl.ca/fin/tax-programs-incentives/personal/nl-child-benefit/"),
    ("8.", "Canada Revenue Agency — Register for My Account (CRA)",
     "canada.ca/en/revenue-agency/services/e-services/digital-services-individuals/account-individuals.html"),
    ("9.", "Canada Revenue Agency — GST/HST Credit",
     "canada.ca/en/revenue-agency/services/child-family-benefits/goods-services-tax-harmonized-sales-tax-gst-hst-credit.html"),
    ("10.", "Association for New Canadians — St. John's NL",
     "ancnl.ca"),
    ("11.", "Canada Revenue Agency — RC66 Canada Child Benefits Application",
     "canada.ca/en/revenue-agency/services/forms-publications/forms/rc66.html"),
    ("12.", "Wealthsimple Tax — NETFILE-certified free filing software",
     "simpletax.ca"),
    ("13.", "Canada Revenue Agency — 2025 Tax Rates and Brackets",
     "canada.ca/en/revenue-agency/services/tax/individuals/frequently-asked-questions-individuals/canadian-income-tax-rates-individuals-current-previous-years.html"),
]

y = Inches(1.42)
for num, title, url in refs:
    txb(slide, num, Inches(0.3), y, Inches(0.4), Inches(0.3),
        font_size=11, bold=True, color=DARK_BLUE)
    txb(slide, title, Inches(0.75), y, Inches(5.2), Inches(0.3),
        font_size=11, bold=True, color=BLACK)
    txb(slide, url, Inches(6.1), y, Inches(6.9), Inches(0.3),
        font_size=10, color=MED_GRAY, italic=True)
    y += Inches(0.36)

footer_bar(slide)


# ═══════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════
out_path = r"C:\Users\Lenovo\OneDrive\Documents\IMNL\NL_Tax_Basics_Newcomers_2025.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
