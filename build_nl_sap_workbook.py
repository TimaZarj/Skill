"""
NL Parent Essentials – Simple Workbook Builder
Owner: Tima Zarj  |  Start: St. John's, NL, Canada
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

# ── Colours ────────────────────────────────────────────────────────────────
DARK_BLUE  = "1e3a5f"
LIGHT_BLUE = "eef4fb"
WHITE      = "FFFFFF"
MID_BLUE   = "2d6096"
GREEN      = "1a7a1a"
RED        = "C00000"
AMBER      = "7B3F00"

thin = Side(style="thin", color="b0c4de")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
TODAY  = date.today().strftime("%B %d, %Y")
OWNER  = "Tima Zarj"


# ── Styling helpers ────────────────────────────────────────────────────────
def header(cell, text=""):
    if text:
        cell.value = text
    cell.fill      = PatternFill(fill_type="solid", fgColor=DARK_BLUE)
    cell.font      = Font(bold=True, color=WHITE, size=10)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = BORDER


def data(cell, value, row_i, wrap=False, bold=False, colour=None):
    cell.value     = value
    bg = LIGHT_BLUE if row_i % 2 == 0 else WHITE
    cell.fill      = PatternFill(fill_type="solid", fgColor=bg)
    cell.font      = Font(size=10, bold=bold, color=colour or "000000")
    cell.alignment = Alignment(vertical="top", wrap_text=wrap)
    cell.border    = BORDER


def title(ws, row, text, size=13):
    c = ws.cell(row=row, column=1, value=text)
    c.font      = Font(bold=True, size=size, color=DARK_BLUE)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22


def write_table(ws, headers, rows, start_row, wrap_cols=None, row_height=None):
    """Write a header row + data rows. Returns next free row number."""
    wrap_cols = wrap_cols or set()
    for ci, h in enumerate(headers, 1):
        header(ws.cell(row=start_row, column=ci), h)
    for ri, row in enumerate(rows, 1):
        if row_height:
            ws.row_dimensions[start_row + ri].height = row_height
        for ci, val in enumerate(row, 1):
            data(ws.cell(row=start_row + ri, column=ci),
                 val, ri, wrap=(ci in wrap_cols))
    return start_row + len(rows) + 1


def auto_fit(ws, max_w=70, min_w=10):
    for col in ws.columns:
        best = min_w
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                best = max(best, min(len(str(cell.value)) + 3, max_w))
        ws.column_dimensions[col_letter].width = best


# ── Build workbook ─────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
wb.remove(wb.active)


# ══════════════════════════════════════════════════════════════════════════
# COVER
# ══════════════════════════════════════════════════════════════════════════
cv = wb.create_sheet("Cover")
cv.sheet_view.showGridLines = False

# Light background
for r in range(1, 25):
    for c in range(1, 5):
        cv.cell(row=r, column=c).fill = PatternFill(fill_type="solid", fgColor="f0f5fb")

# Dark blue banner rows 5-9
for r in range(5, 10):
    for c in range(1, 5):
        cv.cell(row=r, column=c).fill = PatternFill(fill_type="solid", fgColor=DARK_BLUE)

def cv_cell(row, text, bold=False, size=12, colour=DARK_BLUE):
    c = cv.cell(row=row, column=2, value=text)
    c.font      = Font(bold=bold, size=size, color=colour)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

cv_cell(2,  "NL Parent Essentials",             bold=True, size=26)
cv_cell(3,  "A Business Starter Guide",          bold=False, size=15, colour=MID_BLUE)

cv_cell(6,  "YOUR STEP-BY-STEP PLAN",            bold=True, size=18, colour=WHITE)
cv_cell(7,  "From St. John's, NL to Canada-Wide",bold=False, size=12, colour="d0e4f7")
cv_cell(8,  "Beginner Friendly",                 bold=False, size=11, colour="aac8e8")

cv_cell(11, f"Owner:  {OWNER}",                  size=11, colour="333333")
cv_cell(12, "Location:  St. John's, Newfoundland & Labrador, Canada", size=11, colour="333333")
cv_cell(13, f"Date:  {TODAY}",                   size=11, colour="333333")
cv_cell(14, "Stage:  Phase 1 – Local (St. John's)", size=11, colour="333333")
cv_cell(15, "Next:   Phase 2 – Canada-Wide",     size=11, colour="555555")

cv.column_dimensions["A"].width = 3
cv.column_dimensions["B"].width = 55
cv.column_dimensions["C"].width = 3
for r in [2, 3, 6, 7]:
    cv.row_dimensions[r].height = 34


# ══════════════════════════════════════════════════════════════════════════
# 1. OVERVIEW
# ══════════════════════════════════════════════════════════════════════════
ov = wb.create_sheet("Overview")
ov.freeze_panes = "A2"

title(ov, 1, "Overview – What Is This Project?", size=14)

# Plain-English info block
info = [
    ("Project Name",  "NL Parent Essentials"),
    ("Owner",         OWNER),
    ("Location",      "St. John's, Newfoundland & Labrador, Canada"),
    ("What It Is",    ("An online shop and price-tracker for parents in St. John's. "
                       "It finds the best deals on baby and kids' products from local "
                       "and online stores, then shows them in one easy place.")),
    ("Why It Matters","Parents in NL often pay more than the rest of Canada. "
                       "This project helps them save money and shop smarter."),
    ("Phase 1 Goal",  "Launch in St. John's – get 100 local users in the first 3 months."),
    ("Phase 2 Goal",  "Expand across Canada after Phase 1 proves the idea works."),
    ("Tools Used",    "Simple website + price-scraping bot + Claude AI + Google Sheets / Excel"),
    ("Budget",        "Low-cost startup. Most tools have free tiers to begin with."),
    ("Status",        "Planning Stage"),
]

for ri, (label, value) in enumerate(info, start=3):
    lc = ov.cell(row=ri, column=1, value=label)
    lc.font      = Font(bold=True, size=10, color=DARK_BLUE)
    lc.alignment = Alignment(vertical="top")
    vc = ov.cell(row=ri, column=2, value=value)
    vc.font      = Font(size=10)
    vc.alignment = Alignment(wrap_text=True, vertical="top")
    ov.row_dimensions[ri].height = 30 if ri in (6, 7, 8) else 18

ov.column_dimensions["A"].width = 18
ov.column_dimensions["B"].width = 75

# Simple tool/platform table
title(ov, 14, "Tools & Platforms (Simple Overview)", size=12)
tool_headers = ["Tool / Platform", "What It Does", "Cost to Start", "Skill Needed"]
tool_rows = [
    ["Simple Website (Wix or WordPress)", "Your online store where parents browse deals", "Free or ~$15/month", "Beginner"],
    ["Python Script",                     "Automatically checks prices on websites",      "Free",               "Beginner (with help)"],
    ["Claude AI (this tool)",             "Helps write the price-checking script",         "Free tier available","None – just chat"],
    ["Excel / Google Sheets",             "Tracks your data and shows simple reports",     "Free",               "Beginner"],
    ["GitHub",                            "Saves your code safely online",                 "Free",               "Beginner"],
    ["Netlify or Vercel",                 "Puts your website live on the internet",        "Free",               "Beginner"],
]
write_table(ov, tool_headers, tool_rows, start_row=15, wrap_cols={2})
auto_fit(ov, max_w=50)
ov.column_dimensions["B"].width = 48


# ══════════════════════════════════════════════════════════════════════════
# 2. REQUIREMENTS
# ══════════════════════════════════════════════════════════════════════════
rq = wb.create_sheet("Requirements")
rq.freeze_panes = "A2"

title(rq, 1, "Requirements – What the Project Needs to Do", size=14)

title(rq, 3, "What It Must Do (Functional)", size=12)
fr_headers = ["#", "Priority", "What It Needs to Do", "How We Know It Works", "Done?"]
fr_rows = [
    ["1","Must Have",
     "Show a list of baby and kids' products with prices from St. John's stores",
     "Products appear on the website with correct prices",
     "Not yet"],
    ["2","Must Have",
     "Automatically update prices every day so they are always current",
     "Prices refresh every morning without anyone doing it manually",
     "Not yet"],
    ["3","Must Have",
     "Let parents search for a product by name (e.g. 'diapers', 'stroller')",
     "Search box works and shows results in under 3 seconds",
     "Not yet"],
    ["4","Must Have",
     "Show which store has the cheapest price for each product",
     "Cheapest store is clearly highlighted in green",
     "Not yet"],
    ["5","Should Have",
     "Let parents sign up to get email alerts when a product price drops",
     "Alert email arrives within 1 hour of a price drop",
     "Not yet"],
    ["6","Should Have",
     "Work well on a phone (mobile-friendly)",
     "Website looks good and is easy to use on iPhone and Android",
     "Not yet"],
    ["7","Nice to Have",
     "Show a simple price history chart so parents can see trends",
     "Chart shows last 30 days of prices for any product",
     "Not yet"],
]
next_row = write_table(rq, fr_headers, fr_rows, start_row=4, wrap_cols={3, 4}, row_height=36)

title(rq, next_row + 1, "What It Must Be Like (Non-Functional)", size=12)
nfr_headers = ["#", "Category", "Requirement", "Simple Target"]
nfr_rows = [
    ["1","Speed",       "Website loads quickly",                  "Opens in under 3 seconds"],
    ["2","Reliability", "Website stays online",                   "Works 99% of the time"],
    ["3","Privacy",     "No personal data shared without consent","Follows Canadian privacy law (PIPEDA)"],
    ["4","Easy to Use", "Anyone can use it without a tutorial",   "A first-time visitor finds what they need in 2 clicks"],
    ["5","Low Cost",    "Stays affordable to run",                "Under $50/month to operate in Phase 1"],
]
write_table(rq, nfr_headers, nfr_rows, start_row=next_row + 2, wrap_cols={3, 4}, row_height=30)
auto_fit(rq, max_w=55)
rq.column_dimensions["A"].width = 5
rq.column_dimensions["C"].width = 52
rq.column_dimensions["D"].width = 42


# ══════════════════════════════════════════════════════════════════════════
# 3. PROCESS MODEL
# ══════════════════════════════════════════════════════════════════════════
pm = wb.create_sheet("Process Model")
pm.freeze_panes = "A2"

title(pm, 1, "Process Model – How We Build It, Step by Step", size=14)

phases = [
    {
        "name":  "Phase 1 – Plan It  (Month 1)",
        "steps": [
            ("Step 1", "Write down exactly what the project should do (you are reading this now!)"),
            ("Step 2", "List all the St. John's stores and websites you want to track prices from"),
            ("Step 3", "Decide on a name and simple logo for the project"),
            ("Step 4", "Set up free accounts: GitHub, Netlify, Claude AI, Google Sheets"),
        ]
    },
    {
        "name":  "Phase 2 – Build It  (Month 2)",
        "steps": [
            ("Step 1", "Use Claude AI to write a simple Python script that checks prices on one website"),
            ("Step 2", "Test the script and make sure it collects the right information"),
            ("Step 3", "Save the collected prices into a Google Sheet automatically"),
            ("Step 4", "Build a very simple webpage that displays the prices from the Sheet"),
        ]
    },
    {
        "name":  "Phase 3 – Launch It Locally  (Month 3)",
        "steps": [
            ("Step 1", "Put the website live at a free address (e.g. nlparentessentials.netlify.app)"),
            ("Step 2", "Share it with 10 parents in St. John's and ask for honest feedback"),
            ("Step 3", "Fix anything that is confusing or broken based on the feedback"),
            ("Step 4", "Add more stores and products based on what parents ask for"),
        ]
    },
    {
        "name":  "Phase 4 – Grow It  (Months 4–6)",
        "steps": [
            ("Step 1", "Add price-drop email alerts so parents get notified automatically"),
            ("Step 2", "Add a mobile-friendly design so it works great on phones"),
            ("Step 3", "Try to get 100 regular users in St. John's"),
            ("Step 4", "Start tracking how many people visit and what they search for"),
        ]
    },
    {
        "name":  "Phase 5 – Expand Canada-Wide  (Month 7+)",
        "steps": [
            ("Step 1", "Add stores from other Canadian cities (Halifax, Toronto, Vancouver)"),
            ("Step 2", "Upgrade the website to handle more visitors"),
            ("Step 3", "Look into getting a custom domain name (e.g. nlparentessentials.ca)"),
            ("Step 4", "Decide if you want to add advertising or keep it free for parents"),
        ]
    },
]

phase_fill = PatternFill(fill_type="solid", fgColor=MID_BLUE)
cur = 3
for phase in phases:
    # Phase banner
    pc = pm.cell(row=cur, column=1, value=phase["name"])
    pc.fill = phase_fill
    pc.font = Font(bold=True, color=WHITE, size=11)
    pc.alignment = Alignment(horizontal="left", vertical="center")
    pm.row_dimensions[cur].height = 24
    pm.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=3)
    cur += 1

    # Sub-headers
    for ci, h in enumerate(["Step", "What To Do", "Who"], start=1):
        header(pm.cell(row=cur, column=ci), h)
    cur += 1

    for ri, (num, desc) in enumerate(phase["steps"], 1):
        for ci, val in enumerate([num, desc, OWNER], 1):
            data(pm.cell(row=cur, column=ci), val, ri, wrap=(ci == 2))
        pm.row_dimensions[cur].height = 30
        cur += 1
    cur += 1  # gap

pm.column_dimensions["A"].width = 10
pm.column_dimensions["B"].width = 68
pm.column_dimensions["C"].width = 18


# ══════════════════════════════════════════════════════════════════════════
# 4. IMPLEMENTATION
# ══════════════════════════════════════════════════════════════════════════
im = wb.create_sheet("Implementation")
im.freeze_panes = "A2"

title(im, 1, "Implementation – Simple Action Plan", size=14)

title(im, 3, "Monthly Plan", size=12)
plan_headers = ["Month", "Focus", "Main Tasks", "Result", "Status"]
plan_rows = [
    ["Month 1", "Planning",
     "Set up accounts, write requirements, list stores to track",
     "Everything ready to start building",  "Not Started"],
    ["Month 2", "First Build",
     "Write price-checking script with Claude AI, test it, connect to Google Sheets",
     "Script checks prices from 2-3 stores automatically",  "Not Started"],
    ["Month 3", "First Launch",
     "Put website live, share with 10 people in St. John's, collect feedback",
     "Real people using the site, first feedback received", "Not Started"],
    ["Month 4", "Improve",
     "Fix bugs, add more stores, add email alerts for price drops",
     "Better experience, more users signing up",            "Not Started"],
    ["Month 5", "Grow Local",
     "Promote in St. John's Facebook groups, parent communities",
     "50+ regular users in St. John's",                     "Not Started"],
    ["Month 6", "Review & Plan Canada",
     "Check what worked, decide which Canadian cities to add next",
     "Decision made on Canada-wide expansion",               "Not Started"],
    ["Month 7+","Expand Canada-Wide",
     "Add stores from Halifax, Toronto, Calgary, Vancouver",
     "Canada-wide coverage for parents",                     "Not Started"],
]
next_row = write_table(im, plan_headers, plan_rows, start_row=4,
                       wrap_cols={3, 4}, row_height=36)

title(im, next_row + 1, "Simple Tech Toolkit", size=12)
tech_headers = ["Tool", "What It Is", "Why You Need It", "Cost"]
tech_rows = [
    ["Python 3",         "Free programming language",
     "Runs your price-checking script",      "Free"],
    ["Claude AI",        "AI assistant (this tool)",
     "Helps you write and fix your script",  "Free tier"],
    ["Google Sheets",    "Online spreadsheet",
     "Stores and displays your price data",  "Free"],
    ["Wix or WordPress", "Website builder",
     "Your online store front for parents",  "Free or ~$15/mo"],
    ["GitHub",           "Code storage website",
     "Saves your code and keeps it safe",    "Free"],
    ["Netlify",          "Website hosting",
     "Makes your website visible online",    "Free"],
    ["Gmail",            "Email",
     "Sends price-drop alerts to parents",   "Free"],
    ["Canva",            "Design tool",
     "Makes simple logos and graphics",      "Free"],
]
write_table(im, tech_headers, tech_rows, start_row=next_row + 2,
            wrap_cols={2, 3})
auto_fit(im, max_w=50)
im.column_dimensions["C"].width = 40
im.column_dimensions["D"].width = 18


# ══════════════════════════════════════════════════════════════════════════
# 5. WEB SCRAPING
# ══════════════════════════════════════════════════════════════════════════
sc = wb.create_sheet("Web Scraping")
sc.freeze_panes = "A2"

title(sc, 1, "Web Scraping – Where We Get the Prices From", size=14)

title(sc, 3, "Price Sources – St. John's & Canadian Online Stores", size=12)
src_headers = ["#", "Store Name", "Website",
               "What to Track", "How Often", "Phase"]
src_rows = [
    ["1","Walmart Canada",    "walmart.ca",
     "Diapers, formula, baby food, clothing",    "Daily", "Phase 1"],
    ["2","Costco Canada",     "costco.ca",
     "Bulk diapers, formula, wipes, snacks",     "Daily", "Phase 1"],
    ["3","Babies R Us",       "toysrus.ca",
     "Strollers, car seats, baby gear",          "Daily", "Phase 1"],
    ["4","Amazon Canada",     "amazon.ca",
     "Almost everything – best for comparison",  "Daily", "Phase 1"],
    ["5","Canadian Tire",     "canadiantire.ca",
     "Baby safety items, outdoor gear",          "Weekly","Phase 1"],
    ["6","Shoppers Drug Mart","shoppersdrugmart.ca",
     "Formula, medicine, diapers (NL stores)",   "Daily", "Phase 1"],
    ["7","Real Canadian Superstore","realcanadiansuperstore.ca",
     "Baby food, wipes, everyday essentials",    "Daily", "Phase 1"],
    ["8","Well.ca",           "well.ca",
     "Organic baby products, natural items",     "Weekly","Phase 2"],
    ["9","Target (US prices)","target.com",
     "Price comparison with US market",          "Weekly","Phase 2"],
]
next_row = write_table(sc, src_headers, src_rows, start_row=4,
                       wrap_cols={4}, row_height=30)

title(sc, next_row + 1, "What Claude AI Helps With (Scraping Tasks)", size=12)
role_headers = ["Task", "What Claude AI Does",
                "You Provide", "You Get Back"]
role_rows = [
    ["Write the script",
     "Writes Python code to check prices on a website",
     "The website URL you want to track",
     "A working script you can run"],
    ["Fix errors",
     "Explains what went wrong and fixes the code",
     "The error message you see",
     "Fixed, working code"],
    ["Clean the data",
     "Removes duplicates and fixes messy prices",
     "Your raw price list",
     "A clean, organised price table"],
    ["Compare prices",
     "Finds the cheapest store for each product",
     "Prices from multiple stores",
     "A sorted list: cheapest to most expensive"],
    ["Write the alert email",
     "Writes the email parents receive when a price drops",
     "The product and old vs new price",
     "A friendly email ready to send"],
    ["Explain the data",
     "Turns numbers into simple sentences for parents",
     "Your data table",
     "Plain English summary (e.g. 'Diapers are 20% cheaper this week')"],
]
write_table(sc, role_headers, role_rows, start_row=next_row + 2,
            wrap_cols={2, 3, 4}, row_height=40)
auto_fit(sc, max_w=50)
sc.column_dimensions["A"].width = 22
sc.column_dimensions["B"].width = 48
sc.column_dimensions["C"].width = 30
sc.column_dimensions["D"].width = 42


# ══════════════════════════════════════════════════════════════════════════
# 6. CLAUDE CODE PLAN
# ══════════════════════════════════════════════════════════════════════════
cc = wb.create_sheet("Claude Code Plan")
cc.freeze_panes = "A2"

title(cc, 1, "Claude AI Tasks – Copy & Paste These Prompts to Get Started", size=14)
cc_headers = ["#", "Task Name", "When to Use It",
              "Copy This Prompt into Claude AI", "What You Get"]
cc_rows = [
    ["1","Check prices on one store",
     "Month 2 – first build",
     ('Write me a simple Python script that goes to walmart.ca and '
      'finds the price of diapers. Save the product name, price, '
      'and date to a CSV file called prices.csv. '
      'I am a beginner so please explain each line.'),
     "A working Python script with clear explanations"],

    ["2","Add a second store",
     "Month 2 – expanding",
     ('I have a Python script that checks prices on walmart.ca. '
      'Please update it to also check amazon.ca for the same products '
      'and add those prices to the same CSV file with a column '
      'called "Store" so I can tell them apart.'),
     "Updated script that checks 2 stores at once"],

    ["3","Clean up messy prices",
     "Month 2-3 – after first data",
     ('I have a CSV file with product prices but some entries have '
      'dollar signs, spaces, or say "Out of stock". '
      'Write Python code to clean this file: '
      'remove $, convert to numbers, replace out-of-stock with blank. '
      'Save the clean version as prices_clean.csv.'),
     "Clean, ready-to-use price data"],

    ["4","Find the cheapest store",
     "Month 3 – for the website",
     ('I have a CSV with columns: Product, Price, Store. '
      'Write Python code that groups by Product, finds the Store '
      'with the lowest Price, and saves a summary table as '
      'cheapest_deals.csv. This is for a parent deals website '
      'in St. John\'s NL Canada.'),
     "A simple deals table showing best price per product"],

    ["5","Send a price drop email",
     "Month 4 – alert feature",
     ('Write simple Python code that reads prices_today.csv and '
      'prices_yesterday.csv, finds any product where the price '
      'dropped by more than 10%, and prints a friendly email '
      'I can send to parents. '
      'Example subject: "Good news! Pampers just got cheaper in St. John\'s"'),
     "Ready-to-send price alert emails"],

    ["6","Run the script every day automatically",
     "Month 4 – automation",
     ('I have a Python script called check_prices.py. '
      'How do I make it run automatically every morning at 7am '
      'on my Windows computer without me doing anything? '
      'Please give me simple step-by-step instructions.'),
     "Step-by-step setup for automatic daily price checks"],

    ["7","Show prices on a simple webpage",
     "Month 3 – website build",
     ('I have a CSV file called cheapest_deals.csv with columns: '
      'Product, Best Price, Best Store, Date. '
      'Write a simple HTML page that shows this as a nice table '
      'for parents. Make it look clean and work on mobile phones. '
      'Use a blue and white colour scheme.'),
     "A simple, mobile-friendly HTML page showing the deals"],

    ["8","Explain the data in plain English",
     "Month 3-4 – reporting",
     ('Here is my price data for this week: [paste your CSV data here]. '
      'Please write 3 short sentences that I can post in the '
      '"NL Parents" Facebook group to tell them about the best deals '
      'for parents in St. John\'s this week. Keep it friendly and simple.'),
     "3 ready-to-post social media sentences about the best deals"],
]
write_table(cc, cc_headers, cc_rows, start_row=2,
            wrap_cols={4, 5}, row_height=90)
auto_fit(cc, max_w=30)
cc.column_dimensions["A"].width  = 5
cc.column_dimensions["B"].width  = 28
cc.column_dimensions["C"].width  = 22
cc.column_dimensions["D"].width  = 72
cc.column_dimensions["E"].width  = 42
# Ensure prompt column text wraps and aligns top
for row_cells in cc.iter_rows(min_row=3, max_row=len(cc_rows) + 2,
                               min_col=4, max_col=5):
    for cell in row_cells:
        cell.alignment = Alignment(wrap_text=True, vertical="top")


# ══════════════════════════════════════════════════════════════════════════
# 7. DASHBOARD
# ══════════════════════════════════════════════════════════════════════════
db = wb.create_sheet("Dashboard")
db.freeze_panes = "A2"

title(db, 1, "Dashboard – How Is the Project Going?", size=14)

title(db, 3, "Project Progress", size=12)
stat_headers = ["What We Are Tracking", "Goal", "Where We Are Now",
                "Status", "Last Checked"]
stat_rows = [
    ["Plan written and ready",             "Yes",           "Yes",       "Done",        TODAY],
    ["Stores we are tracking",             "7 stores",      "0 stores",  "Not Started", TODAY],
    ["Products tracked",                   "200 products",  "0",         "Not Started", TODAY],
    ["Price checks working automatically", "Yes – daily",   "Not yet",   "Not Started", TODAY],
    ["Website live online",                "Yes",           "Not yet",   "Not Started", TODAY],
    ["Local users (St. John's)",           "100 parents",   "0",         "Not Started", TODAY],
    ["Price-drop alerts working",          "Yes",           "Not yet",   "Not Started", TODAY],
    ["Mobile-friendly website",            "Yes",           "Not yet",   "Not Started", TODAY],
    ["Monthly running cost",               "Under $50/mo",  "$0 so far", "On Track",    TODAY],
    ["Phase 2 (Canada-wide) ready",        "Month 7+",      "Pending",   "Future",      TODAY],
]
next_row = write_table(db, stat_headers, stat_rows, start_row=4,
                       wrap_cols={1}, row_height=24)

# Colour status column
for r in range(5, 5 + len(stat_rows)):
    cell = db.cell(row=r, column=4)
    if cell.value == "Done":
        cell.font = Font(bold=True, size=10, color=GREEN)
    elif cell.value in ("Not Started", "Future"):
        cell.font = Font(size=10, color="888888")
    elif cell.value == "On Track":
        cell.font = Font(bold=True, size=10, color=GREEN)

# Data freshness (simplified for beginner)
title(db, next_row + 1, "How Fresh Is the Price Data?", size=12)
fresh_headers = ["Store", "How Often We Check",
                 "Prices Should Never Be Older Than", "Working?"]
fresh_rows = [
    ["Walmart Canada",      "Every morning (7am)",  "36 hours", "Not yet"],
    ["Amazon Canada",       "Every morning (7am)",  "36 hours", "Not yet"],
    ["Costco Canada",       "Every morning (7am)",  "36 hours", "Not yet"],
    ["Babies R Us",         "Every morning (7am)",  "36 hours", "Not yet"],
    ["Shoppers Drug Mart",  "Every morning (7am)",  "36 hours", "Not yet"],
    ["Real Canadian Superstore","Every morning (7am)","36 hours","Not yet"],
    ["Canadian Tire",       "Once a week (Monday)", "8 days",   "Not yet"],
    ["Well.ca",             "Once a week (Monday)", "8 days",   "Not yet"],
]
write_table(db, fresh_headers, fresh_rows, start_row=next_row + 2,
            row_height=22)
auto_fit(db, max_w=50)
db.column_dimensions["A"].width = 30
db.column_dimensions["B"].width = 28
db.column_dimensions["C"].width = 38
db.column_dimensions["D"].width = 14


# ══════════════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════════════
output = (r"C:\Users\Lenovo\OneDrive\Documents"
          r"\Tech NL AI Course\NLRoots"
          r"\NL_Parent_Essentials_SAP_Workbook.xlsx")
wb.save(output)
print(f"Saved: {output}")
print(f"Sheets ({len(wb.sheetnames)}): {wb.sheetnames}")
