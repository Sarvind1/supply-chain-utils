#!/usr/bin/env python3
"""Creates IS_Engine_Counter_Proposal_Tracker.xlsx"""

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_DATE_DDMMYY
from datetime import date, timedelta

OUTPUT = "/Users/teq-admin/Downloads/IS_Engine_Counter_Proposal_Tracker.xlsx"

# ── colour palette ────────────────────────────────────────────────────────────
NAVY      = "1F3864"
MED_BLUE  = "2E75B6"
WHITE     = "FFFFFF"
GREY_HDR  = "D9D9D9"
GREY_BDR  = "BFBFBF"

STREAM_A_FILL = "BDD7EE"   # light blue
STREAM_B_FILL = "C6EFCE"   # light green
STREAM_C_FILL = "FFEB9C"   # light yellow
STREAM_D_FILL = "FCE4D6"   # light orange
GOLD_FILL     = "FFD700"

STATUS_NS   = "D9D9D9"  # grey
STATUS_IP   = "F4B942"  # orange
STATUS_DN   = "92D050"  # green
STATUS_SK   = "FF9999"  # light red

GANTT_A = "4472C4"
GANTT_B = "70AD47"
GANTT_C = "FFD966"
GANTT_D = "ED7D31"

# ── helper fills / fonts ──────────────────────────────────────────────────────
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=10, color="000000", name="Arial"):
    return Font(bold=bold, size=size, color=color, name=name)

def center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left(wrap=False):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

THIN = Side(style="thin", color=GREY_BDR)
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def border_all(ws, row, col):
    ws.cell(row=row, column=col).border = THIN_BORDER

def style_cell(cell, bg=None, bold=False, size=10, color="000000",
               align=None, wrap=False, number_format=None):
    if bg:
        cell.fill = fill(bg)
    cell.font = font(bold=bold, size=size, color=color)
    cell.alignment = align or left(wrap)
    if number_format:
        cell.number_format = number_format
    cell.border = THIN_BORDER

def set_title_row(ws, row, text, merge_end_col, bg=NAVY, size=14):
    ws.merge_cells(start_row=row, start_column=1,
                   end_row=row, end_column=merge_end_col)
    c = ws.cell(row=row, column=1, value=text)
    style_cell(c, bg=bg, bold=True, size=size, color=WHITE, align=center())
    ws.row_dimensions[row].height = 28

def apply_border_range(ws, min_row, max_row, min_col, max_col):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = THIN_BORDER

# ── dates ──────────────────────────────────────────────────────────────────────
def d(day, month, year=2026):
    return date(year, month, day)

DATE_FMT = "DD-MMM"

# ── workbook ──────────────────────────────────────────────────────────────────
wb = Workbook()

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 1 – Counter Proposal Overview
# ═════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "Counter Proposal Overview"

# title
set_title_row(ws1, 1, "IS ENGINE – COUNTER PROPOSAL TRACKER", 3)
set_title_row(ws1, 2,
    "Tailored AI  |  Revised: 3-Week Accelerated Plan  |  Parallel Execution Model",
    3, bg=MED_BLUE, size=11)
ws1.row_dimensions[2].height = 22

# blank row
ws1.row_dimensions[3].height = 10

# key changes header
ws1.merge_cells("A4:C4")
c = ws1.cell(row=4, column=1, value="KEY CHANGES")
style_cell(c, bg=NAVY, bold=True, size=11, color=WHITE, align=center())
ws1.row_dimensions[4].height = 22

# column headers
headers = ["Item", "Original Proposal", "Counter Proposal"]
for col, h in enumerate(headers, 1):
    c = ws1.cell(row=5, column=col, value=h)
    style_cell(c, bg=MED_BLUE, bold=True, size=10, color=WHITE, align=center())
ws1.row_dimensions[5].height = 20

# data rows
rows = [
    ("Duration",            "4 Weeks",                    "3 Weeks"),
    ("SDR Hiring",          "Week 2 (sequential)",        "Week 1 (parallel with content)"),
    ("Content/Scripts",     "Week 2 (after hiring)",      "Week 1 (parallel with hiring)"),
    ("Training",            "Week 3",                     "Week 2 (25-27 Mar)"),
    ("Pilot Calling",       "Week 4",                     "Week 3 (30 Mar – 3 Apr)"),
    ("Total Pilot Calls",   "Not specified",              "250 calls"),
    ("Engagement Fee",      "₹85,000",                    ""),
]
for i, (item, orig, counter) in enumerate(rows, 6):
    bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"
    for col, val in enumerate([item, orig, counter], 1):
        c = ws1.cell(row=i, column=col, value=val)
        style_cell(c, bg=bg, size=10, align=left() if col == 1 else center())
    ws1.row_dimensions[i].height = 18

# parallel execution note
ws1.row_dimensions[13].height = 10
ws1.merge_cells("A14:C14")
c = ws1.cell(row=14, column=1,
             value="⚡  SDR Hiring + ICP/Content run simultaneously in Week 1, saving ~1 week")
style_cell(c, bg="FFF2CC", bold=True, size=10, color="7F6000",
           align=center())
ws1.row_dimensions[14].height = 22

# column widths
ws1.column_dimensions["A"].width = 28
ws1.column_dimensions["B"].width = 30
ws1.column_dimensions["C"].width = 30

ws1.freeze_panes = "A3"

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 2 – Accelerated Task Tracker
# ═════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Accelerated Task Tracker")

# title rows
set_title_row(ws2, 1, "ACCELERATED TASK TRACKER – IS ENGINE COUNTER PROPOSAL", 9)
col_headers = ["Stream","Task","Owner","Start Date","End Date",
               "Duration (days)","Status","Priority","Notes"]
for col, h in enumerate(col_headers, 1):
    c = ws2.cell(row=2, column=col, value=h)
    style_cell(c, bg=NAVY, bold=True, size=10, color=WHITE, align=center(wrap=True))
ws2.row_dimensions[1].height = 28
ws2.row_dimensions[2].height = 28

# column widths
widths = [9, 46, 26, 11, 11, 14, 13, 10, 36]
for i, w in enumerate(widths, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# stream section header helper
def section_header(ws, row, text, bg=MED_BLUE):
    ws.merge_cells(start_row=row, start_column=1,
                   end_row=row, end_column=9)
    c = ws.cell(row=row, column=1, value=text)
    style_cell(c, bg=bg, bold=True, size=10, color=WHITE, align=left())
    ws.row_dimensions[row].height = 20

STREAM_BG = {"A": STREAM_A_FILL, "B": STREAM_B_FILL,
             "C": STREAM_C_FILL, "D": STREAM_D_FILL}
STREAM_SEC = {"A": "3A6DB5", "B": "4CAF50", "C": "C9A800", "D": "C05A00"}

tasks = [
    # stream, task, owner, start_d, end_d, status, priority, notes, milestone
    # STREAM A
    ("A","Document ICP – India market","Anshuman",d(18,3),d(19,3),"Not Started","High","",False),
    ("A","Document ICP – Middle East market","Anshuman",d(18,3),d(19,3),"Not Started","High","",False),
    ("A","Capture value propositions & use cases","Anshuman + Founders",d(18,3),d(19,3),"Not Started","High","",False),
    ("A","Define buyer personas & decision-makers","Anshuman",d(19,3),d(20,3),"Not Started","High","",False),
    ("A","Map competitive positioning","Anshuman",d(19,3),d(20,3),"Not Started","Medium","Skip per notes",False),
    ("A","Design funnel stages (Lead→Meeting→QO→Proposal→Close)","Anshuman",d(18,3),d(19,3),"Not Started","High","",False),
    ("A","Define entry/exit criteria for each stage","Anshuman",d(19,3),d(20,3),"Not Started","High","",False),
    ("A","Set up CRM pipeline","Anshuman + Founders",d(20,3),d(21,3),"Not Started","High","Internal tracker to start",False),
    ("A","Create activity & outcome metrics framework","Anshuman",d(20,3),d(21,3),"Not Started","Medium","",False),
    ("A","Develop call scripts – India market","Anshuman",d(20,3),d(22,3),"Not Started","High","",False),
    ("A","Develop call scripts – ME market","Anshuman",d(20,3),d(22,3),"Not Started","Medium","Skip per notes",False),
    ("A","Create email templates (India & ME)","Anshuman",d(21,3),d(22,3),"Not Started","High","",False),
    ("A","Build multi-touch cadence playbooks","Anshuman",d(21,3),d(22,3),"Not Started","High","",False),
    ("A","Build objection-handling guide","Anshuman",d(22,3),d(23,3),"Not Started","High","",False),
    ("A","Design qualification checklist & discovery framework","Anshuman",d(22,3),d(23,3),"Not Started","High","",False),
    # STREAM B
    ("B","Define ideal SDR profile and competencies","Anshuman",d(18,3),d(18,3),"Not Started","High","",False),
    ("B","Create SDR job description","Anshuman",d(18,3),d(19,3),"Done","High","",False),
    ("B","Build interview scorecard","Anshuman",d(19,3),d(19,3),"Not Started","High","",False),
    ("B","Post job & source candidates","Founders",d(18,3),d(20,3),"Not Started","High","",False),
    ("B","Candidate evaluation & selection","Founders + Anshuman",d(20,3),d(23,3),"Not Started","High","⚑ Finish by 23-Mar",False),
    ("B","Compensation guidance (Bangalore benchmarks)","Anshuman",d(20,3),d(20,3),"Skip","Low","Skip per notes",False),
    ("B","SDR onboarded & start date confirmed","Founders",d(23,3),d(23,3),"Not Started","High","",True),
    # STREAM C
    ("C","Product & value proposition deep-dive","Anshuman + SDR",d(25,3),d(25,3),"Not Started","High","",False),
    ("C","Sales process & CRM training","Anshuman + SDR",d(25,3),d(25,3),"Not Started","High","",False),
    ("C","Call script role-plays & practice sessions","Anshuman + SDR",d(25,3),d(27,3),"Not Started","High","⚑ 25–27 Mar",False),
    ("C","Live call coaching & feedback","Anshuman + SDR",d(26,3),d(27,3),"Not Started","High","",False),
    ("C","Email & LinkedIn messaging best practices","Anshuman + SDR",d(26,3),d(26,3),"Not Started","Medium","",False),
    ("C","Mock discovery calls","Anshuman + SDR",d(27,3),d(27,3),"Not Started","High","⚑ 25–27 Mar",False),
    ("C","Shadow prospecting calls & real-time feedback","Anshuman",d(27,3),d(28,3),"Not Started","High","",False),
    # STREAM D
    ("D","Execute pilot – India (50-100 accounts)","SDR + Anshuman",d(30,3),d(3,4),"Not Started","High","250 calls target",False),
    ("D","Execute pilot – Middle East (30-50 accounts)","SDR + Anshuman",d(30,3),d(3,4),"Not Started","High","Requires FreJun",False),
    ("D","Loop founders into key conversations","Founders + Anshuman",d(30,3),d(3,4),"Not Started","High","",False),
    ("D","Document learnings & optimize messaging","Anshuman",d(2,4),d(3,4),"Not Started","High","",False),
    ("D","Finalize inside sales playbook","Anshuman",d(2,4),d(3,4),"Not Started","High","",False),
    ("D","Create 30-60-90 day execution roadmap","Anshuman",d(2,4),d(3,4),"Not Started","High","",False),
    ("D","Develop weekly reporting template","Anshuman",d(3,4),d(3,4),"Not Started","Medium","",False),
    ("D","Handover session with both founders","Anshuman + Founders",d(3,4),d(3,4),"Not Started","High","",True),
]

STATUS_COLOR = {
    "Not Started": STATUS_NS,
    "In Progress":  STATUS_IP,
    "Done":         STATUS_DN,
    "Skip":         STATUS_SK,
}

current_stream = None
data_row = 3

for task in tasks:
    stream, name, owner, start, end, status, priority, notes, milestone = task

    # insert stream section header
    if stream != current_stream:
        labels = {
            "A": "STREAM A – ICP, Content & Scripts  (Week 1 – parallel)",
            "B": "STREAM B – SDR Hiring  (Week 1 – parallel with Stream A)",
            "C": "STREAM C – Training  (Week 2: 25-27 Mar)",
            "D": "STREAM D – Pilot Execution  (Week 3: 30 Mar – 3 Apr)",
        }
        section_header(ws2, data_row, labels[stream], bg=STREAM_SEC[stream])
        data_row += 1
        current_stream = stream

    row_bg = GOLD_FILL if milestone else STREAM_BG[stream]
    row_font_bold = milestone

    vals = [stream, name, owner, start, end, None, status, priority, notes]
    for col, val in enumerate(vals, 1):
        c = ws2.cell(row=data_row, column=col, value=val)
        if col == 6:
            # duration formula
            c.value = f"=E{data_row}-D{data_row}+1"
            style_cell(c, bg=row_bg, bold=row_font_bold, size=10,
                       align=center())
        elif col in (4, 5):
            style_cell(c, bg=row_bg, bold=row_font_bold, size=10,
                       align=center(), number_format="DD-MMM")
        elif col == 7:
            style_cell(c, bg=STATUS_COLOR.get(val, "FFFFFF"),
                       bold=row_font_bold, size=10, align=center())
        elif col == 8:
            p_bg = {"High": "FFE699", "Medium": "DDEBF7",
                    "Low": "E2EFDA"}.get(val, "FFFFFF")
            style_cell(c, bg=p_bg, bold=row_font_bold, size=10,
                       align=center())
        else:
            style_cell(c, bg=row_bg, bold=row_font_bold, size=10,
                       align=left(wrap=True))

    ws2.row_dimensions[data_row].height = 18
    data_row += 1

ws2.freeze_panes = "A3"
ws2.auto_filter.ref = f"A2:I2"

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 3 – Visual Timeline (Gantt)
# ═════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Visual Timeline")

# date range 18-Mar to 3-Apr = 17 days
gantt_start = date(2026, 3, 18)
gantt_end   = date(2026, 4, 3)
day_count   = (gantt_end - gantt_start).days + 1  # 17
days        = [gantt_start + timedelta(i) for i in range(day_count)]

# columns: A=Task, B=Stream, C=Start, D=End, then E onward = days
FIXED_COLS = 4
DATE_COL_START = FIXED_COLS + 1  # col 5 = E

# Row 1: title + merged date span header
ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=FIXED_COLS)
c = ws3.cell(row=1, column=1, value="ACCELERATED 3-WEEK GANTT")
style_cell(c, bg=NAVY, bold=True, size=13, color=WHITE, align=center())

ws3.merge_cells(start_row=1, start_column=DATE_COL_START,
                end_row=1, end_column=DATE_COL_START + day_count - 1)
c = ws3.cell(row=1, column=DATE_COL_START, value="18-Mar  →  3-Apr")
style_cell(c, bg=NAVY, bold=True, size=11, color=WHITE, align=center())
ws3.row_dimensions[1].height = 28

# Row 2: fixed col headers + day numbers
fixed_hdrs = ["Task", "Stream", "Start", "End"]
for col, h in enumerate(fixed_hdrs, 1):
    c = ws3.cell(row=2, column=col, value=h)
    style_cell(c, bg=MED_BLUE, bold=True, size=9, color=WHITE, align=center())

WEEKEND = {5, 6}  # Saturday=5, Sunday=6 (weekday())
for i, day in enumerate(days):
    col = DATE_COL_START + i
    label = f"{day.day}\n{'Mar' if day.month == 3 else 'Apr'}"
    c = ws3.cell(row=2, column=col, value=label)
    is_wknd = day.weekday() in WEEKEND
    bg = "C9C9C9" if is_wknd else MED_BLUE
    fg = "000000" if is_wknd else WHITE
    style_cell(c, bg=bg, bold=True, size=8, color=fg,
               align=center(wrap=True))

ws3.row_dimensions[2].height = 28

# Key tasks subset (~15, skipping "Skip" tasks)
gantt_tasks = [
    ("Document ICP – India market",          "A", d(18,3), d(19,3)),
    ("Capture value props & use cases",      "A", d(18,3), d(19,3)),
    ("Design funnel stages",                 "A", d(18,3), d(19,3)),
    ("Develop call scripts – India",         "A", d(20,3), d(22,3)),
    ("Create email templates & cadence",     "A", d(21,3), d(22,3)),
    ("Build objection-handling guide",       "A", d(22,3), d(23,3)),
    ("Define SDR profile & JD",              "B", d(18,3), d(19,3)),
    ("Post job & source candidates",         "B", d(18,3), d(20,3)),
    ("Candidate evaluation & selection",     "B", d(20,3), d(23,3)),
    ("SDR onboarded ★",                      "B", d(23,3), d(23,3)),
    ("Product deep-dive & CRM training",     "C", d(25,3), d(25,3)),
    ("Call script role-plays & practice",    "C", d(25,3), d(27,3)),
    ("Mock discovery calls",                 "C", d(27,3), d(27,3)),
    ("Execute pilot – India",                "D", d(30,3), d(3,4)),
    ("Document learnings & playbook",        "D", d(2,4),  d(3,4)),
    ("Handover session ★",                   "D", d(3,4),  d(3,4)),
]

GANTT_COLOR = {"A": GANTT_A, "B": GANTT_B, "C": GANTT_C, "D": GANTT_D}
GANTT_FONT_DARK = {"C"}  # yellow needs dark font

for r, (name, stream, start, end) in enumerate(gantt_tasks, 3):
    ws3.cell(row=r, column=1, value=name).border = THIN_BORDER
    ws3.cell(row=r, column=1).font = Font(name="Arial", size=9)
    ws3.cell(row=r, column=1).alignment = left()
    ws3.cell(row=r, column=1).fill = fill(STREAM_BG[stream])

    ws3.cell(row=r, column=2, value=stream).border = THIN_BORDER
    ws3.cell(row=r, column=2).font = Font(name="Arial", size=9, bold=True)
    ws3.cell(row=r, column=2).alignment = center()
    ws3.cell(row=r, column=2).fill = fill(STREAM_BG[stream])

    ws3.cell(row=r, column=3, value=start).border = THIN_BORDER
    ws3.cell(row=r, column=3).number_format = "DD-MMM"
    ws3.cell(row=r, column=3).font = Font(name="Arial", size=9)
    ws3.cell(row=r, column=3).alignment = center()

    ws3.cell(row=r, column=4, value=end).border = THIN_BORDER
    ws3.cell(row=r, column=4).number_format = "DD-MMM"
    ws3.cell(row=r, column=4).font = Font(name="Arial", size=9)
    ws3.cell(row=r, column=4).alignment = center()

    hex_col = GANTT_COLOR[stream]
    font_col = "000000" if stream in GANTT_FONT_DARK else "FFFFFF"

    for i, day in enumerate(days):
        col = DATE_COL_START + i
        c = ws3.cell(row=r, column=col)
        c.border = THIN_BORDER
        if start <= day <= end:
            c.fill = fill(hex_col)
            c.value = ""
            c.font = Font(name="Arial", size=9, color=font_col)
        else:
            # weekend light grey
            if day.weekday() in WEEKEND:
                c.fill = fill("EDEDED")

    ws3.row_dimensions[r].height = 18

# column widths
ws3.column_dimensions["A"].width = 30
ws3.column_dimensions["B"].width = 7
ws3.column_dimensions["C"].width = 9
ws3.column_dimensions["D"].width = 9
for i in range(day_count):
    col_letter = get_column_letter(DATE_COL_START + i)
    ws3.column_dimensions[col_letter].width = 3.5

ws3.freeze_panes = "E3"

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 4 – Critical Path & Decisions
# ═════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Critical Path & Decisions")

ws4.column_dimensions["A"].width = 36
ws4.column_dimensions["B"].width = 34
ws4.column_dimensions["C"].width = 24
ws4.column_dimensions["D"].width = 13
ws4.column_dimensions["E"].width = 13

row = 1

# SECTION 1 – Critical Path
set_title_row(ws4, row, "CRITICAL PATH & KEY DECISIONS", 5)
ws4.row_dimensions[row].height = 28
row += 1

ws4.merge_cells(f"A{row}:E{row}")
c = ws4.cell(row=row, column=1, value="SECTION 1 – Critical Path")
style_cell(c, bg=MED_BLUE, bold=True, size=11, color=WHITE, align=left())
ws4.row_dimensions[row].height = 22
row += 1

cp_headers = ["Critical Task", "Finish By", "Target", "Notes"]
for col, h in enumerate(cp_headers, 1):
    c = ws4.cell(row=row, column=col, value=h)
    style_cell(c, bg=NAVY, bold=True, size=10, color=WHITE, align=center())
ws4.row_dimensions[row].height = 20
row += 1

cp_rows = [
    ("Support candidate evaluation & selection",
     "23-Mar", "Founders",
     "SDR must be onboarded before training starts"),
    ("Practice sessions, Training & Discovery calls",
     "27-Mar", "Anshuman + SDR",
     "Compressed 3-day block"),
    ("Pilot Calling",
     "3-Apr", "SDR + Anshuman",
     "250 calls across India & ME"),
]
for i, (task, finish, target, note) in enumerate(cp_rows):
    bg = "FFF2CC" if i == 0 else ("E2EFDA" if i == 1 else "FCE4D6")
    for col, val in enumerate([task, finish, target, note], 1):
        c = ws4.cell(row=row, column=col, value=val)
        style_cell(c, bg=bg, size=10, align=left(wrap=True))
    ws4.row_dimensions[row].height = 20
    row += 1

row += 1  # blank

# SECTION 2 – Decisions Required
ws4.merge_cells(f"A{row}:E{row}")
c = ws4.cell(row=row, column=1, value="SECTION 2 – Decisions Required")
style_cell(c, bg=MED_BLUE, bold=True, size=11, color=WHITE, align=left())
ws4.row_dimensions[row].height = 22
row += 1

dec_headers = ["Decision", "Options", "Owner", "Deadline", "Status"]
for col, h in enumerate(dec_headers, 1):
    c = ws4.cell(row=row, column=col, value=h)
    style_cell(c, bg=NAVY, bold=True, size=10, color=WHITE, align=center())
ws4.row_dimensions[row].height = 20
row += 1

decisions = [
    ("CRM Tool",               "Spreadsheet vs HubSpot/Zoho/Pipedrive", "Founders",      "19-Mar", "Pending"),
    ("ME Market Scripts",      "Build now vs defer",                     "Founders",      "20-Mar", "Pending"),
    ("Compensation benchmark", "Accept Anshuman guidance vs own research","Founders",     "21-Mar", "Pending"),
    ("Apollo subscription",    "Subscribe now",                          "Founders",      "21-Mar", "Pending"),
    ("FreJun subscription",    "Subscribe for ME pilot",                 "Founders",      "28-Mar", "Pending"),
]
for i, dec_row in enumerate(decisions):
    bg = "F2F2F2" if i % 2 == 0 else "FFFFFF"
    for col, val in enumerate(dec_row, 1):
        c = ws4.cell(row=row, column=col, value=val)
        style_cell(c, bg=bg, size=10, align=left(wrap=True))
    ws4.row_dimensions[row].height = 18
    row += 1

row += 1  # blank

# SECTION 3 – What's Skipped
ws4.merge_cells(f"A{row}:E{row}")
c = ws4.cell(row=row, column=1, value="SECTION 3 – What's Skipped vs Original Proposal")
style_cell(c, bg=MED_BLUE, bold=True, size=11, color=WHITE, align=left())
ws4.row_dimensions[row].height = 22
row += 1

skip_headers = ["Item", "Original Proposal", "Counter Decision", "Reason", ""]
for col, h in enumerate(skip_headers, 1):
    c = ws4.cell(row=row, column=col, value=h)
    style_cell(c, bg=NAVY, bold=True, size=10, color=WHITE, align=center())
ws4.row_dimensions[row].height = 20
row += 1

skips = [
    ("ME call scripts",    "Included", "Skip initially", "Reduce week 1 workload", ""),
    ("Compensation guidance","Included","Skip",           "Low value add",          ""),
    ("4th week buffer",    "Included", "Removed",        "Parallel execution removes need",""),
]
for i, sk in enumerate(skips):
    bg = "FFF2CC" if i % 2 == 0 else "FFFFFF"
    for col, val in enumerate(sk, 1):
        c = ws4.cell(row=row, column=col, value=val)
        style_cell(c, bg=bg, size=10, align=left(wrap=True))
    ws4.row_dimensions[row].height = 18
    row += 1

ws4.freeze_panes = "A3"

# ── save ──────────────────────────────────────────────────────────────────────
wb.save(OUTPUT)
print(f"Saved: {OUTPUT}")
