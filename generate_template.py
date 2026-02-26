#!/usr/bin/env python3
"""
Residency Rank List Builder — Template Generator

Generates a weighted decision-matrix spreadsheet (.xlsx) to help medical
students build data-driven residency match lists.

Usage:
    python generate_template.py                     # default output
    python generate_template.py -o my_ranklist.xlsx  # custom filename
    python generate_template.py --slots 25           # 25 program slots (default 30)

Requirements:
    pip install openpyxl
"""

import argparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation


# ═══════════════════════════════════════════
# CONFIGURATION — edit these to customize
# ═══════════════════════════════════════════

# Categories and criteria. Each tuple is (name, description).
# Add, remove, or reorder freely. Weights default to 5 (adjustable in the sheet).
CATEGORIES = [
    ("Program & Training Quality", "2E8B8B", [
        ("Strength of Program",    "Overall clinical training quality, case volume & variety, faculty teaching"),
        ("Program Notoriety",      "National reputation, name recognition, where graduates end up"),
        ("Board Pass Rate",        "First-time board exam pass rate relative to national average"),
        ("Fellowship Placement",   "Track record placing graduates into competitive fellowships"),
        ("Research Opportunities", "Protected research time, funding, faculty mentorship for scholarly work"),
        ("Program Size",           "Residents per class — small tight-knit group vs. large cohort with more resources"),
        ("Advanced or Categorical","How well the program type fits your medical school and career path"),
        ("Curriculum & Didactics", "Quality of lectures, board prep integration, simulation, journal clubs"),
        ("Program Director",       "PD's leadership style, accessibility, reputation, investment in resident success"),
        ("Intern Year",            "Quality of intern year structure, where it's done, how well it prepares you"),
    ]),
    ("Culture & Fit", "7B68AE", [
        ("Interview Experience",       "Organization, transparency, how welcoming the interview day felt"),
        ("Class Vibe",                 "Resident camaraderie, how you connected with current residents"),
        ("Diversity & Inclusion",      "Commitment to DEI, representation in faculty and residents"),
        ("Resident Wellness & Support","Mental health resources, wellness initiatives, burnout prevention"),
        ("Faculty Approachability",    "How accessible and supportive attendings are day-to-day"),
    ]),
    ("Lifestyle & Location", "CD6155", [
        ("Location",                       "City/region desirability, urban vs. suburban vs. rural, things to do"),
        ("Geographic Proximity to Family", "Distance to family, ease of visiting, travel logistics"),
        ("Cost of Living",                 "Housing affordability, salary-to-COL ratio, financial comfort"),
        ("Work Hours",                     "Average weekly hours, call frequency, in-house vs. home call"),
        ("Schedule Flexibility / Vacation","PTO days, swap policies, parental leave, scheduling autonomy"),
        ("Partner Opportunities",          "Job market, community, and quality of life for your partner"),
    ]),
    ("Career & Compensation", "6B8E23", [
        ("Salary & Benefits",     "Base salary, health insurance, retirement match, relocation stipend"),
        ("Moonlighting",          "Permitted? Available? Earning potential beyond base salary"),
        ("Alumni Network",        "Strength of post-residency connections, job placement support"),
        ("Subspecialty Exposure",  "Breadth of subspecialty rotations available during training"),
    ]),
]

NUM_CUSTOM_SLOTS = 10
CUSTOM_COLOR = "808080"

# ═══════════════════════════════════════════
# STYLE CONSTANTS
# ═══════════════════════════════════════════

DARK_BLUE   = "1B3A5C"
MED_BLUE    = "2E75B6"
LIGHT_BLUE  = "D6E4F0"
ACCENT_GOLD = "F4B942"
ACCENT_GREEN= "70AD47"
WHITE       = "FFFFFF"
LIGHT_GRAY  = "F2F2F2"
MED_GRAY    = "D9D9D9"
INPUT_YELLOW= "FFF2CC"
SHIFT_UP    = "C6EFCE"
SHIFT_DOWN  = "FFC7CE"
SHIFT_SAME  = "FFFFCC"

def _font(bold=False, size=10, color="000000", name="Arial"):
    return Font(name=name, bold=bold, size=size, color=color)

def _fill(color):
    return PatternFill("solid", fgColor=color)

THIN_BORDER = Border(
    left=Side(style="thin", color=MED_GRAY),
    right=Side(style="thin", color=MED_GRAY),
    top=Side(style="thin", color=MED_GRAY),
    bottom=Side(style="thin", color=MED_GRAY),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def build_template(num_slots=30):
    """Build and return a fully-wired openpyxl Workbook."""

    wb = Workbook()

    # Flatten categories + custom slots
    all_criteria = []
    cat_ranges = []
    idx = 0
    for cat_name, cat_color, items in CATEGORIES:
        start = idx
        for crit_name, desc in items:
            all_criteria.append((crit_name, desc, cat_name, cat_color))
            idx += 1
        cat_ranges.append((cat_name, cat_color, start, idx - 1))

    custom_start = idx
    for i in range(1, NUM_CUSTOM_SLOTS + 1):
        all_criteria.append((
            f"Custom Criterion {i}",
            "Rename this on the Weights tab and set weight > 0 to activate",
            "Custom Criteria", CUSTOM_COLOR,
        ))
        idx += 1
    cat_ranges.append(("Custom Criteria", CUSTOM_COLOR, custom_start, idx - 1))

    NUM_CRITERIA = len(all_criteria)

    # ───────────────────────────────────────
    # SHEET 1: Instructions
    # ───────────────────────────────────────
    ws = wb.active
    ws.title = "Instructions"
    ws.sheet_properties.tabColor = DARK_BLUE
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 95

    lines = [
        ("RESIDENCY RANK LIST BUILDER", True, DARK_BLUE, WHITE, 14),
        ("", False, None, None, 10),
        ("HOW IT WORKS", True, MED_BLUE, WHITE, 12),
        ("", False, None, None, 10),
        ("Step 0 (Optional): Enter Your Initial List  →  'Initial List' tab", True, None, DARK_BLUE, 11),
        ("Type your programs in the order you're currently leaning. This becomes your 'gut feeling' baseline. Names auto-flow to all other tabs. Skip this and type directly on Program Scoring if you prefer.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 1: Set Your Weights  →  'Weights & Criteria' tab", True, None, DARK_BLUE, 11),
        ("Rate how important each criterion is to YOU on a scale of 0–10. 10 = top priority, 1 = barely matters, 0 = excluded entirely.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 2: Score Each Program  →  'Program Scoring' tab", True, None, DARK_BLUE, 11),
        ("Rate each program 1–5 on every criterion. This tab hides weighted scores so you can score honestly without anchoring.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 3: See Your Rankings  →  'Match List' tab", True, None, DARK_BLUE, 11),
        ("Rank and Weighted Score are the first two columns. Use the dropdown filters to sort by any column.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 4: See What Changed  →  'Biggest Shifts' tab", True, None, DARK_BLUE, 11),
        ("Compares your initial gut-feeling order to the data-driven ranking. See which programs rose, fell, or stayed put.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 5: Add Notes  →  'Program Notes' tab", True, None, DARK_BLUE, 11),
        ("Capture pros, cons, gut feelings, plus reference info like city, size, salary, and call schedule.", False, None, None, 10),
        ("", False, None, None, 10),
        ("Step 6: Understand the Math  →  'Formula Reference' tab", True, None, DARK_BLUE, 11),
        ("See the formula, a worked example, and a live breakdown of how much each criterion contributes.", False, None, None, 10),
        ("", False, None, None, 10),
        ("REMEMBER: The numbers inform your gut — they don't replace it.", True, None, "CD6155", 11),
        ("", False, None, None, 10),
        ("SCORING GUIDE", True, MED_BLUE, WHITE, 12),
        ("", False, None, None, 10),
        ("For most criteria, use a 1–5 scale:", True, None, DARK_BLUE, 11),
        ("1 = Poor / Dealbreaker         — Seriously lacking or bad fit", False, None, None, 10),
        ("2 = Below Average               — Noticeable weakness", False, None, None, 10),
        ("3 = Average / Neutral            — Meets expectations, nothing special", False, None, None, 10),
        ("4 = Above Average               — A real strength", False, None, None, 10),
        ("5 = Excellent                          — Best you've seen, major draw", False, None, None, 10),
        ("", False, None, None, 10),
        ("For binary (yes/no) criteria:", True, None, DARK_BLUE, 11),
        ("Some criteria are yes-or-no (e.g., moonlighting allowed? advanced vs. categorical?). Score them as:", False, None, None, 10),
        ("    1 = No / doesn't have it / bad fit for me", False, None, None, 10),
        ("    5 = Yes / has it / great fit for me", False, None, None, 10),
        ("    3 = Neutral / doesn't apply / unsure", False, None, None, 10),
        ("This keeps binary criteria on the same 1–5 scale so the weights work correctly.", False, None, None, 10),
        ("", False, None, None, 10),
        ("ADDING & REMOVING CRITERIA", True, MED_BLUE, WHITE, 12),
        ("", False, None, None, 10),
        (f"To add: Rename any of the {NUM_CUSTOM_SLOTS} Custom Criterion slots on the Weights tab, set weight > 0, and score programs. Already wired into all formulas.", False, None, None, 10),
        ("To remove: Set any criterion's weight to 0. It's excluded from all calculations.", False, None, None, 10),
        ("", False, None, None, 10),
        ("COLOR LEGEND", True, MED_BLUE, WHITE, 12),
        ("", False, None, None, 10),
        ("Yellow cells = Your inputs — edit these!", False, None, None, 10),
        ("Blue cells = Calculated automatically — don't edit", False, None, None, 10),
        ("Gold cells = Final rank — don't edit", False, None, None, 10),
    ]
    for i, (text, bold, bg, fg, size) in enumerate(lines, 1):
        cell = ws.cell(row=i, column=2, value=text)
        cell.font = _font(bold=bold, size=size, color=fg or "000000")
        if bg:
            cell.fill = _fill(bg)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for off, clr in enumerate([INPUT_YELLOW, LIGHT_BLUE, ACCENT_GOLD]):
        ws.cell(row=len(lines) - 2 + off, column=1).fill = _fill(clr)
    ws.row_dimensions[1].height = 35

    # ───────────────────────────────────────
    # SHEET 2: Initial List
    # ───────────────────────────────────────
    ws_init = wb.create_sheet("Initial List")
    ws_init.sheet_properties.tabColor = "E67E22"
    ws_init.column_dimensions["A"].width = 4
    ws_init.column_dimensions["B"].width = 14
    ws_init.column_dimensions["C"].width = 45

    ws_init.merge_cells("B1:C1")
    ws_init.cell(row=1, column=2, value="YOUR INITIAL RANK LIST").font = _font(True, 13, WHITE)
    ws_init.cell(row=1, column=2).fill = _fill(DARK_BLUE)
    ws_init.cell(row=1, column=2).alignment = CENTER
    ws_init.cell(row=1, column=3).fill = _fill(DARK_BLUE)
    ws_init.row_dimensions[1].height = 30

    ws_init.merge_cells("B2:C2")
    ws_init.cell(row=2, column=2, value="Enter programs in your current gut-feeling order (#1 = top choice)").font = _font(size=10, color=DARK_BLUE)
    ws_init.cell(row=2, column=2).alignment = CENTER

    for c, h in [(2, "Initial Rank"), (3, "Program Name")]:
        cell = ws_init.cell(row=4, column=c, value=h)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    init_data_start = 5
    for i in range(num_slots):
        r = init_data_start + i
        ws_init.row_dimensions[r].height = 24
        rc = ws_init.cell(row=r, column=2, value=i + 1)
        rc.font = _font(True, 11, DARK_BLUE)
        rc.alignment = CENTER
        rc.border = THIN_BORDER
        rc.fill = _fill(LIGHT_GRAY if i % 2 else WHITE)
        nc = ws_init.cell(row=r, column=3)
        nc.font = _font(color="0000FF")
        nc.fill = _fill(INPUT_YELLOW)
        nc.alignment = Alignment(horizontal="left", vertical="center")
        nc.border = THIN_BORDER

    nr = init_data_start + num_slots + 1
    ws_init.merge_cells(f"B{nr}:C{nr}")
    ws_init.cell(row=nr, column=2, value="💡 This step is optional. Your initial order is used in 'Biggest Shifts' to show how data changed your thinking.").font = _font(size=9, color="666666")
    ws_init.cell(row=nr, column=2).alignment = LEFT_WRAP

    # ───────────────────────────────────────
    # SHEET 3: Weights & Criteria
    # ───────────────────────────────────────
    ws_wt = wb.create_sheet("Weights & Criteria")
    ws_wt.sheet_properties.tabColor = MED_BLUE
    ws_wt.column_dimensions["A"].width = 4
    ws_wt.column_dimensions["B"].width = 32
    ws_wt.column_dimensions["C"].width = 65
    ws_wt.column_dimensions["D"].width = 14

    ws_wt.merge_cells("B1:D1")
    ws_wt.cell(row=1, column=2, value="WEIGHTS & CRITERIA").font = _font(True, 13, WHITE)
    ws_wt.cell(row=1, column=2).fill = _fill(DARK_BLUE)
    ws_wt.cell(row=1, column=2).alignment = CENTER
    for c in range(2, 5):
        ws_wt.cell(row=1, column=c).fill = _fill(DARK_BLUE)
    ws_wt.row_dimensions[1].height = 30

    ws_wt.merge_cells("B2:D2")
    ws_wt.cell(row=2, column=2, value="Set each weight 0–10  |  0 = excluded  |  1 = barely matters  |  10 = top priority").font = _font(size=10, color=DARK_BLUE)
    ws_wt.cell(row=2, column=2).alignment = CENTER

    for c, h in [(2, "Criterion"), (3, "What to Consider"), (4, "Weight (0-10)")]:
        cell = ws_wt.cell(row=4, column=c, value=h)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    weight_rows = []
    row = 5
    all_cats = list(CATEGORIES) + [("Custom Criteria", CUSTOM_COLOR, [(f"Custom Criterion {i}", "Rename this on the Weights tab and set weight > 0 to activate") for i in range(1, NUM_CUSTOM_SLOTS + 1)])]

    for cat_name, cat_color, items in all_cats:
        ws_wt.merge_cells(f"B{row}:D{row}")
        ws_wt.cell(row=row, column=2, value=cat_name).font = _font(True, 10, WHITE)
        ws_wt.cell(row=row, column=2).fill = _fill(cat_color)
        for c in range(2, 5):
            ws_wt.cell(row=row, column=c).fill = _fill(cat_color)
            ws_wt.cell(row=row, column=c).border = THIN_BORDER
        ws_wt.row_dimensions[row].height = 26
        row += 1
        for crit_name, desc in items:
            is_custom = crit_name.startswith("Custom")
            ws_wt.cell(row=row, column=2, value=crit_name).font = _font(True, 10, DARK_BLUE)
            ws_wt.cell(row=row, column=2).alignment = LEFT_WRAP
            ws_wt.cell(row=row, column=2).border = THIN_BORDER
            ws_wt.cell(row=row, column=2).fill = _fill(INPUT_YELLOW) if is_custom else _fill(WHITE)
            ws_wt.cell(row=row, column=3, value=desc).font = _font(size=9, color="555555")
            ws_wt.cell(row=row, column=3).alignment = LEFT_WRAP
            ws_wt.cell(row=row, column=3).border = THIN_BORDER
            ws_wt.cell(row=row, column=3).fill = _fill(INPUT_YELLOW) if is_custom else _fill(WHITE)
            wt = ws_wt.cell(row=row, column=4, value=0 if is_custom else 5)
            wt.font = _font(color="0000FF")
            wt.fill = _fill(INPUT_YELLOW)
            wt.alignment = CENTER
            wt.border = THIN_BORDER
            weight_rows.append(row)
            ws_wt.row_dimensions[row].height = 30
            row += 1

    dv = DataValidation(type="whole", operator="between", formula1=0, formula2=10)
    dv.error = "Enter 0–10"
    ws_wt.add_data_validation(dv)
    for wr in weight_rows:
        dv.add(ws_wt.cell(row=wr, column=4))

    tr = row + 1
    ws_wt.merge_cells(f"B{tr}:D{tr}")
    ws_wt.cell(row=tr, column=2, value="💡 Custom slots: Rename column B, update description in C, set weight > 0 to activate.").font = _font(size=9, color="666666")
    ws_wt.cell(row=tr, column=2).alignment = LEFT_WRAP

    # ───────────────────────────────────────
    # SHEET 4: Program Scoring
    # ───────────────────────────────────────
    ws_sc = wb.create_sheet("Program Scoring")
    ws_sc.sheet_properties.tabColor = ACCENT_GREEN
    sc_start = 2
    sc_end = sc_start + NUM_CRITERIA - 1

    ws_sc.column_dimensions["A"].width = 36
    for c in range(sc_start, sc_end + 1):
        ws_sc.column_dimensions[get_column_letter(c)].width = 15

    ws_sc.merge_cells(f"A1:{get_column_letter(sc_end)}1")
    ws_sc.cell(row=1, column=1, value="PROGRAM SCORING  —  Rate each program 1–5 on every criterion").font = _font(True, 13, WHITE)
    ws_sc.cell(row=1, column=1).fill = _fill(DARK_BLUE)
    ws_sc.cell(row=1, column=1).alignment = CENTER
    for c in range(1, sc_end + 1):
        ws_sc.cell(row=1, column=c).fill = _fill(DARK_BLUE)
    ws_sc.row_dimensions[1].height = 30

    # Category headers row 2
    ci = sc_start
    for cat_name, cat_color, si, ei in cat_ranges:
        s, e = ci, ci + (ei - si)
        if s != e:
            ws_sc.merge_cells(f"{get_column_letter(s)}2:{get_column_letter(e)}2")
        ws_sc.cell(row=2, column=s, value=cat_name).font = _font(True, 9, WHITE)
        ws_sc.cell(row=2, column=s).fill = _fill(cat_color)
        ws_sc.cell(row=2, column=s).alignment = CENTER
        for c in range(s, e + 1):
            ws_sc.cell(row=2, column=c).fill = _fill(cat_color)
            ws_sc.cell(row=2, column=c).border = THIN_BORDER
        ci = e + 1

    # Criterion headers row 3 — linked to Weights tab
    ws_sc.cell(row=3, column=1, value="Program").font = _font(True, 10, WHITE)
    ws_sc.cell(row=3, column=1).fill = _fill(MED_BLUE)
    ws_sc.cell(row=3, column=1).alignment = CENTER
    ws_sc.cell(row=3, column=1).border = THIN_BORDER
    for i in range(NUM_CRITERIA):
        c = sc_start + i
        cell = ws_sc.cell(row=3, column=c)
        cell.value = f"='Weights & Criteria'!B{weight_rows[i]}"
        cell.font = _font(True, 8, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    ws_sc.row_dimensions[3].height = 40

    dv_sc = DataValidation(type="whole", operator="between", formula1=1, formula2=5)
    dv_sc.error = "Enter 1–5"
    ws_sc.add_data_validation(dv_sc)

    data_start = 4
    for pi in range(num_slots):
        r = data_start + pi
        ws_sc.row_dimensions[r].height = 24
        bg = LIGHT_GRAY if pi % 2 else WHITE
        pc = ws_sc.cell(row=r, column=1, value=f"='Initial List'!C{init_data_start + pi}")
        pc.font = _font(size=10)
        pc.alignment = Alignment(horizontal="left", vertical="center")
        pc.border = THIN_BORDER
        pc.fill = _fill(bg)
        for i in range(NUM_CRITERIA):
            c = sc_start + i
            sc = ws_sc.cell(row=r, column=c)
            sc.font = _font(color="0000FF")
            sc.fill = _fill(INPUT_YELLOW)
            sc.alignment = CENTER
            sc.border = THIN_BORDER
            sc.number_format = '0'
            dv_sc.add(sc)

    ws_sc.freeze_panes = "B4"
    nr = data_start + num_slots + 1
    ws_sc.merge_cells(f"A{nr}:{get_column_letter(sc_end)}{nr}")
    ws_sc.cell(row=nr, column=1, value="💡 Score honestly! 1=Poor, 2=Below Avg, 3=Average, 4=Above Avg, 5=Excellent. Binary: 1=No, 5=Yes, 3=Neutral.").font = _font(size=9, color="666666")
    ws_sc.cell(row=nr, column=1).alignment = LEFT_WRAP

    # ───────────────────────────────────────
    # SHEET 5: Match List
    # ───────────────────────────────────────
    ws_ml = wb.create_sheet("Match List")
    ws_ml.sheet_properties.tabColor = ACCENT_GOLD
    ML_RANK = 1
    ML_WS = 2
    ML_PROG = 3
    ml_sc_start = 4
    ml_sc_end = ml_sc_start + NUM_CRITERIA - 1
    ml_last = ml_sc_end

    ws_ml.column_dimensions["A"].width = 8
    ws_ml.column_dimensions["B"].width = 16
    ws_ml.column_dimensions["C"].width = 36
    for c in range(ml_sc_start, ml_sc_end + 1):
        ws_ml.column_dimensions[get_column_letter(c)].width = 15

    ws_ml.merge_cells(f"A1:{get_column_letter(ml_last)}1")
    ws_ml.cell(row=1, column=1, value="MATCH LIST  —  Final Rankings  (use column filters ▼ to sort)").font = _font(True, 13, WHITE)
    ws_ml.cell(row=1, column=1).fill = _fill(DARK_BLUE)
    ws_ml.cell(row=1, column=1).alignment = CENTER
    for c in range(1, ml_last + 1):
        ws_ml.cell(row=1, column=c).fill = _fill(DARK_BLUE)
    ws_ml.row_dimensions[1].height = 30

    # Category headers row 2
    ci = ml_sc_start
    for cat_name, cat_color, si, ei in cat_ranges:
        s, e = ci, ci + (ei - si)
        if s != e:
            ws_ml.merge_cells(f"{get_column_letter(s)}2:{get_column_letter(e)}2")
        ws_ml.cell(row=2, column=s, value=cat_name).font = _font(True, 9, WHITE)
        ws_ml.cell(row=2, column=s).fill = _fill(cat_color)
        ws_ml.cell(row=2, column=s).alignment = CENTER
        for c in range(s, e + 1):
            ws_ml.cell(row=2, column=c).fill = _fill(cat_color)
            ws_ml.cell(row=2, column=c).border = THIN_BORDER
        ci = e + 1

    # Weights row 3
    ws_ml.cell(row=3, column=ML_RANK).border = THIN_BORDER
    ws_ml.cell(row=3, column=ML_WS).border = THIN_BORDER
    ws_ml.cell(row=3, column=ML_PROG, value="WEIGHT →").font = _font(True, 9, DARK_BLUE)
    ws_ml.cell(row=3, column=ML_PROG).alignment = Alignment(horizontal="right", vertical="center")
    ws_ml.cell(row=3, column=ML_PROG).border = THIN_BORDER
    for i, wr in enumerate(weight_rows):
        c = ml_sc_start + i
        cell = ws_ml.cell(row=3, column=c, value=f"='Weights & Criteria'!D{wr}")
        cell.font = _font(True, 9, MED_BLUE)
        cell.fill = _fill(MED_GRAY)
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    # Headers row 4
    ws_ml.cell(row=4, column=ML_RANK, value="Rank").font = _font(True, 10, WHITE)
    ws_ml.cell(row=4, column=ML_RANK).fill = _fill(ACCENT_GOLD)
    ws_ml.cell(row=4, column=ML_RANK).alignment = CENTER
    ws_ml.cell(row=4, column=ML_RANK).border = THIN_BORDER
    ws_ml.cell(row=4, column=ML_WS, value="Weighted\nScore").font = _font(True, 10, WHITE)
    ws_ml.cell(row=4, column=ML_WS).fill = _fill(ACCENT_GREEN)
    ws_ml.cell(row=4, column=ML_WS).alignment = CENTER
    ws_ml.cell(row=4, column=ML_WS).border = THIN_BORDER
    ws_ml.cell(row=4, column=ML_PROG, value="Program").font = _font(True, 10, WHITE)
    ws_ml.cell(row=4, column=ML_PROG).fill = _fill(MED_BLUE)
    ws_ml.cell(row=4, column=ML_PROG).alignment = CENTER
    ws_ml.cell(row=4, column=ML_PROG).border = THIN_BORDER
    for i in range(NUM_CRITERIA):
        c = ml_sc_start + i
        cell = ws_ml.cell(row=4, column=c, value=f"='Weights & Criteria'!B{weight_rows[i]}")
        cell.font = _font(True, 8, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    ws_ml.row_dimensions[4].height = 40

    ml_ds = 5
    ssl = get_column_letter(ml_sc_start)
    sel = get_column_letter(ml_sc_end)
    wl = get_column_letter(ML_WS)

    for pi in range(num_slots):
        r = ml_ds + pi
        sr = data_start + pi
        ws_ml.row_dimensions[r].height = 24
        bg = LIGHT_GRAY if pi % 2 else WHITE

        # Weighted Score
        ws_ml.cell(row=r, column=ML_WS).value = (
            f"=IF(COUNTA('Program Scoring'!{get_column_letter(sc_start)}{sr}:"
            f"{get_column_letter(sc_end)}{sr})=0,\"\","
            f"SUMPRODUCT({ssl}{r}:{sel}{r},{ssl}$3:{sel}$3)/"
            f"IF(SUM({ssl}$3:{sel}$3)=0,1,SUM({ssl}$3:{sel}$3)))"
        )
        wsc = ws_ml.cell(row=r, column=ML_WS)
        wsc.font = _font(True, 11, DARK_BLUE)
        wsc.fill = _fill(LIGHT_BLUE)
        wsc.alignment = CENTER
        wsc.border = THIN_BORDER
        wsc.number_format = '0.00'

        # Rank
        rc = ws_ml.cell(row=r, column=ML_RANK)
        rc.value = f'=IF({wl}{r}="","",RANK({wl}{r},{wl}${ml_ds}:{wl}${ml_ds + num_slots - 1},0))'
        rc.font = _font(True, 11)
        rc.fill = _fill(ACCENT_GOLD)
        rc.alignment = CENTER
        rc.border = THIN_BORDER

        # Program
        pc = ws_ml.cell(row=r, column=ML_PROG, value=f"='Program Scoring'!A{sr}")
        pc.font = _font(size=10)
        pc.alignment = Alignment(horizontal="left", vertical="center")
        pc.border = THIN_BORDER
        pc.fill = _fill(bg)

        for i in range(NUM_CRITERIA):
            cml = ml_sc_start + i
            cell = ws_ml.cell(row=r, column=cml,
                              value=f"='Program Scoring'!{get_column_letter(sc_start + i)}{sr}")
            cell.font = _font(size=10, color="333333")
            cell.alignment = CENTER
            cell.border = THIN_BORDER
            cell.fill = _fill(bg)
            cell.number_format = '0'

    ws_ml.conditional_formatting.add(
        f"{wl}{ml_ds}:{wl}{ml_ds + num_slots - 1}",
        ColorScaleRule(start_type="num", start_value=1, start_color="F8696B",
                       mid_type="num", mid_value=3, mid_color="FFEB84",
                       end_type="num", end_value=5, end_color="63BE7B"))
    ws_ml.auto_filter.ref = f"A4:{get_column_letter(ml_last)}{ml_ds + num_slots - 1}"
    ws_ml.freeze_panes = "D5"

    # ───────────────────────────────────────
    # SHEET 6: Biggest Shifts
    # ───────────────────────────────────────
    ws_sh = wb.create_sheet("Biggest Shifts")
    ws_sh.sheet_properties.tabColor = "E74C3C"
    ws_sh.column_dimensions["A"].width = 36
    ws_sh.column_dimensions["B"].width = 16
    ws_sh.column_dimensions["C"].width = 18
    ws_sh.column_dimensions["D"].width = 14
    ws_sh.column_dimensions["E"].width = 30

    ws_sh.merge_cells("A1:E1")
    ws_sh.cell(row=1, column=1, value="BIGGEST SHIFTS  —  Gut Feeling vs. Data-Driven Ranking").font = _font(True, 13, WHITE)
    ws_sh.cell(row=1, column=1).fill = _fill(DARK_BLUE)
    ws_sh.cell(row=1, column=1).alignment = CENTER
    for c in range(1, 6):
        ws_sh.cell(row=1, column=c).fill = _fill(DARK_BLUE)
    ws_sh.row_dimensions[1].height = 30

    ws_sh.merge_cells("A2:E2")
    ws_sh.cell(row=2, column=1, value="Positive shift = rose (data ranks higher than gut). Negative = fell.").font = _font(size=10, color=DARK_BLUE)
    ws_sh.cell(row=2, column=1).alignment = CENTER

    for c, h in [(1, "Program"), (2, "Initial Rank"), (3, "Weighted Rank"), (4, "Shift"), (5, "What It Means")]:
        cell = ws_sh.cell(row=4, column=c, value=h)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    sds = 5
    for pi in range(num_slots):
        r = sds + pi
        ir = init_data_start + pi
        ws_sh.row_dimensions[r].height = 24
        ws_sh.cell(row=r, column=1, value=f"='Initial List'!C{ir}").font = _font(size=10)
        ws_sh.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws_sh.cell(row=r, column=1).border = THIN_BORDER
        ws_sh.cell(row=r, column=2, value=f"='Initial List'!B{ir}").font = _font(size=10)
        ws_sh.cell(row=r, column=2).alignment = CENTER
        ws_sh.cell(row=r, column=2).border = THIN_BORDER
        ws_sh.cell(row=r, column=3).value = (
            f"=IF(A{r}=\"\",\"\",IFERROR(INDEX('Match List'!A${ml_ds}:A${ml_ds + num_slots - 1},"
            f"MATCH(A{r},'Match List'!C${ml_ds}:C${ml_ds + num_slots - 1},0)),\"\"))"
        )
        ws_sh.cell(row=r, column=3).font = _font(size=10)
        ws_sh.cell(row=r, column=3).alignment = CENTER
        ws_sh.cell(row=r, column=3).border = THIN_BORDER
        ws_sh.cell(row=r, column=4).value = f'=IF(OR(B{r}="",C{r}=""),"",B{r}-C{r})'
        ws_sh.cell(row=r, column=4).font = _font(True, 12)
        ws_sh.cell(row=r, column=4).alignment = CENTER
        ws_sh.cell(row=r, column=4).border = THIN_BORDER
        ws_sh.cell(row=r, column=4).number_format = '+0;-0;0'
        ws_sh.cell(row=r, column=5).value = (
            f'=IF(D{r}="","",IF(D{r}>3,"▲▲ Big riser — data loves this one",'
            f'IF(D{r}>0,"▲ Rose — data ranks higher than gut",'
            f'IF(D{r}=0,"— No change — gut and data agree",'
            f'IF(D{r}>=-3,"▼ Fell — data ranks lower than gut",'
            f'"▼▼ Big drop — worth a second look")))))'
        )
        ws_sh.cell(row=r, column=5).font = _font(size=10, color="555555")
        ws_sh.cell(row=r, column=5).alignment = LEFT_WRAP
        ws_sh.cell(row=r, column=5).border = THIN_BORDER

    shift_range = f"D{sds}:D{sds + num_slots - 1}"
    ws_sh.conditional_formatting.add(shift_range,
        CellIsRule(operator="greaterThan", formula=["0"], fill=_fill(SHIFT_UP), font=_font(True, 12, "006100")))
    ws_sh.conditional_formatting.add(shift_range,
        CellIsRule(operator="lessThan", formula=["0"], fill=_fill(SHIFT_DOWN), font=_font(True, 12, "9C0006")))
    ws_sh.conditional_formatting.add(shift_range,
        CellIsRule(operator="equal", formula=["0"], fill=_fill(SHIFT_SAME), font=_font(True, 12, "9C6500")))
    ws_sh.auto_filter.ref = f"A4:E{sds + num_slots - 1}"

    nr = sds + num_slots + 1
    ws_sh.merge_cells(f"A{nr}:E{nr}")
    ws_sh.cell(row=nr, column=1, value="💡 Big shifts are worth investigating. Risers may be better than you thought; drops may mean your gut is picking up on something the numbers miss.").font = _font(size=9, color="666666")
    ws_sh.cell(row=nr, column=1).alignment = LEFT_WRAP

    # ───────────────────────────────────────
    # SHEET 7: Program Notes
    # ───────────────────────────────────────
    ws_n = wb.create_sheet("Program Notes")
    ws_n.sheet_properties.tabColor = "8DB4E2"
    note_cols = [("A", 36, "Program"), ("B", 40, "Pros"), ("C", 40, "Cons"),
                 ("D", 40, "Gut Feeling / Interview Notes"),
                 ("E", 20, "City"), ("F", 10, "Size"),
                 ("G", 40, "Salary / Pay"), ("H", 40, "Call Schedule")]
    for letter, width, header in note_cols:
        ws_n.column_dimensions[letter].width = width
        c = ord(letter) - 64
        cell = ws_n.cell(row=1, column=c, value=header)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    for pi in range(num_slots):
        r = 2 + pi
        ws_n.cell(row=r, column=1, value=f"='Initial List'!C{init_data_start + pi}").font = _font(True, 10, DARK_BLUE)
        for c in range(1, 9):
            cell = ws_n.cell(row=r, column=c)
            cell.border = THIN_BORDER
            cell.alignment = LEFT_WRAP
            cell.font = _font(size=10)
            if c > 1:
                cell.fill = _fill(INPUT_YELLOW)
        ws_n.row_dimensions[r].height = 60

    # ───────────────────────────────────────
    # SHEET 8: Formula Reference
    # ───────────────────────────────────────
    ws_fr = wb.create_sheet("Formula Reference")
    ws_fr.sheet_properties.tabColor = "555555"
    ws_fr.column_dimensions["A"].width = 4
    ws_fr.column_dimensions["B"].width = 38
    ws_fr.column_dimensions["C"].width = 16
    ws_fr.column_dimensions["D"].width = 16
    ws_fr.column_dimensions["E"].width = 50

    ws_fr.merge_cells("B1:E1")
    ws_fr.cell(row=1, column=2, value="FORMULA REFERENCE").font = _font(True, 13, WHITE)
    ws_fr.cell(row=1, column=2).fill = _fill(DARK_BLUE)
    ws_fr.cell(row=1, column=2).alignment = CENTER
    for c in range(2, 6):
        ws_fr.cell(row=1, column=c).fill = _fill(DARK_BLUE)
    ws_fr.row_dimensions[1].height = 30

    row = 3
    ws_fr.merge_cells(f"B{row}:E{row}")
    ws_fr.cell(row=row, column=2, value="THE WEIGHTED SCORE FORMULA").font = _font(True, 11, WHITE)
    ws_fr.cell(row=row, column=2).fill = _fill(MED_BLUE)
    for c in range(2, 6):
        ws_fr.cell(row=row, column=c).fill = _fill(MED_BLUE)

    row = 5
    ws_fr.merge_cells(f"B{row}:E{row}")
    ws_fr.cell(row=row, column=2, value="Weighted Score  =  Σ ( Score_i × Weight_i )  ÷  Σ ( Weight_i )").font = _font(True, 12, DARK_BLUE)
    ws_fr.cell(row=row, column=2).alignment = CENTER
    ws_fr.row_dimensions[row].height = 35

    row = 7
    for label, desc in [
        ("In plain English:", "Multiply each score by its weight. Sum all products. Divide by sum of weights. Result is a weighted average on a 1–5 scale."),
        ("", ""),
        ("Weights:", "Weight 10 = 10× influence vs weight 1. Weight 0 = excluded entirely."),
        ("", ""),
        ("Scores:", "1–5 scale. Binary criteria: use 1 and 5 (3 for neutral)."),
        ("", ""),
        ("Rank:", "Highest weighted score = #1. Ties share rank."),
        ("", ""),
        ("Shift:", "Initial rank minus weighted rank. Positive = rose. Negative = fell."),
    ]:
        if not label:
            row += 1
            continue
        ws_fr.cell(row=row, column=2, value=label).font = _font(True, 10, DARK_BLUE)
        ws_fr.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws_fr.merge_cells(f"C{row}:E{row}")
        ws_fr.cell(row=row, column=3, value=desc).font = _font(size=10, color="333333")
        ws_fr.cell(row=row, column=3).alignment = LEFT_WRAP
        ws_fr.row_dimensions[row].height = 35
        row += 1

    # Worked example
    row += 1
    ws_fr.merge_cells(f"B{row}:E{row}")
    ws_fr.cell(row=row, column=2, value="WORKED EXAMPLE").font = _font(True, 11, WHITE)
    ws_fr.cell(row=row, column=2).fill = _fill(MED_BLUE)
    for c in range(2, 6):
        ws_fr.cell(row=row, column=c).fill = _fill(MED_BLUE)
    row += 2
    for c, h in [(2, "Criterion"), (3, "Weight"), (4, "Score"), (5, "W × S")]:
        cell = ws_fr.cell(row=row, column=c, value=h)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    row += 1
    exs = row
    for cr, w, s in [("Location", 10, 5), ("Class Vibe", 9, 4), ("Moonlighting", 6, 2)]:
        ws_fr.cell(row=row, column=2, value=cr).font = _font(size=10)
        ws_fr.cell(row=row, column=2).border = THIN_BORDER
        ws_fr.cell(row=row, column=3, value=w).font = _font(color="0000FF")
        ws_fr.cell(row=row, column=3).fill = _fill(INPUT_YELLOW)
        ws_fr.cell(row=row, column=3).alignment = CENTER
        ws_fr.cell(row=row, column=3).border = THIN_BORDER
        ws_fr.cell(row=row, column=4, value=s).font = _font(color="0000FF")
        ws_fr.cell(row=row, column=4).fill = _fill(INPUT_YELLOW)
        ws_fr.cell(row=row, column=4).alignment = CENTER
        ws_fr.cell(row=row, column=4).border = THIN_BORDER
        ws_fr.cell(row=row, column=5, value=f"=C{row}*D{row}").font = _font(True, 10)
        ws_fr.cell(row=row, column=5).alignment = CENTER
        ws_fr.cell(row=row, column=5).border = THIN_BORDER
        ws_fr.cell(row=row, column=5).number_format = '0'
        row += 1
    exe = row - 1
    ws_fr.cell(row=row, column=2, value="TOTALS").font = _font(True, 10, DARK_BLUE)
    ws_fr.cell(row=row, column=2).border = THIN_BORDER
    ws_fr.cell(row=row, column=3, value=f"=SUM(C{exs}:C{exe})").font = _font(True, 10)
    ws_fr.cell(row=row, column=3).alignment = CENTER
    ws_fr.cell(row=row, column=3).border = THIN_BORDER
    ws_fr.cell(row=row, column=4).border = THIN_BORDER
    ws_fr.cell(row=row, column=5, value=f"=SUM(E{exs}:E{exe})").font = _font(True, 10)
    ws_fr.cell(row=row, column=5).alignment = CENTER
    ws_fr.cell(row=row, column=5).border = THIN_BORDER
    ws_fr.cell(row=row, column=5).number_format = '0'
    tr = row
    row += 2
    ws_fr.merge_cells(f"B{row}:E{row}")
    ws_fr.cell(row=row, column=2).value = f'=CONCATENATE("Weighted Score = ",E{tr}," ÷ ",C{tr}," = ",ROUND(E{tr}/C{tr},2)," out of 5")'
    ws_fr.cell(row=row, column=2).font = _font(True, 12, DARK_BLUE)
    ws_fr.cell(row=row, column=2).alignment = CENTER
    ws_fr.cell(row=row, column=2).fill = _fill(LIGHT_BLUE)
    for c in range(2, 6):
        ws_fr.cell(row=row, column=c).fill = _fill(LIGHT_BLUE)
    ws_fr.row_dimensions[row].height = 35

    # Weight breakdown
    row += 2
    ws_fr.merge_cells(f"B{row}:E{row}")
    ws_fr.cell(row=row, column=2, value="YOUR CURRENT WEIGHT BREAKDOWN — Updates automatically").font = _font(True, 11, WHITE)
    ws_fr.cell(row=row, column=2).fill = _fill(MED_BLUE)
    for c in range(2, 6):
        ws_fr.cell(row=row, column=c).fill = _fill(MED_BLUE)
    row += 2
    for c, h in [(2, "Criterion"), (3, "Weight"), (4, "% of Total"), (5, "Priority Level")]:
        cell = ws_fr.cell(row=row, column=c, value=h)
        cell.font = _font(True, 10, WHITE)
        cell.fill = _fill(MED_BLUE)
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    row += 1
    bds = row
    bde = bds + NUM_CRITERIA - 1
    for i, wr in enumerate(weight_rows):
        bg = LIGHT_GRAY if (row - bds) % 2 else WHITE
        ws_fr.cell(row=row, column=2, value=f"='Weights & Criteria'!B{wr}").font = _font(size=10)
        ws_fr.cell(row=row, column=2).alignment = LEFT_WRAP
        ws_fr.cell(row=row, column=2).border = THIN_BORDER
        ws_fr.cell(row=row, column=2).fill = _fill(bg)
        ws_fr.cell(row=row, column=3, value=f"='Weights & Criteria'!D{wr}").font = _font(color="0000FF")
        ws_fr.cell(row=row, column=3).alignment = CENTER
        ws_fr.cell(row=row, column=3).border = THIN_BORDER
        ws_fr.cell(row=row, column=3).fill = _fill(INPUT_YELLOW)
        ws_fr.cell(row=row, column=4).value = f"=IF(SUM(C${bds}:C${bde})=0,0,C{row}/SUM(C${bds}:C${bde}))"
        ws_fr.cell(row=row, column=4).font = _font(True, 10, DARK_BLUE)
        ws_fr.cell(row=row, column=4).alignment = CENTER
        ws_fr.cell(row=row, column=4).border = THIN_BORDER
        ws_fr.cell(row=row, column=4).number_format = '0.0%'
        ws_fr.cell(row=row, column=5).value = f'=IF(C{row}=0,"Excluded",IF(C{row}>=8,"High priority",IF(C{row}>=4,"Moderate priority","Low priority")))'
        ws_fr.cell(row=row, column=5).font = _font(size=10, color="555555")
        ws_fr.cell(row=row, column=5).alignment = CENTER
        ws_fr.cell(row=row, column=5).border = THIN_BORDER
        ws_fr.row_dimensions[row].height = 22
        row += 1

    ws_fr.cell(row=row, column=2, value="TOTAL").font = _font(True, 10, DARK_BLUE)
    ws_fr.cell(row=row, column=2).border = THIN_BORDER
    ws_fr.cell(row=row, column=3, value=f"=SUM(C{bds}:C{bde})").font = _font(True, 10)
    ws_fr.cell(row=row, column=3).alignment = CENTER
    ws_fr.cell(row=row, column=3).border = THIN_BORDER
    ws_fr.cell(row=row, column=4, value=f"=SUM(D{bds}:D{bde})").font = _font(True, 10)
    ws_fr.cell(row=row, column=4).alignment = CENTER
    ws_fr.cell(row=row, column=4).border = THIN_BORDER
    ws_fr.cell(row=row, column=4).number_format = '0.0%'
    ws_fr.cell(row=row, column=5).border = THIN_BORDER

    return wb


def main():
    parser = argparse.ArgumentParser(description="Generate a Residency Rank List Builder spreadsheet")
    parser.add_argument("-o", "--output", default="residency_rank_template.xlsx", help="Output filename")
    parser.add_argument("--slots", type=int, default=30, help="Number of program slots (default: 30)")
    args = parser.parse_args()

    wb = build_template(num_slots=args.slots)
    wb.save(args.output)
    print(f"✅ Generated: {args.output}")
    print(f"   {args.slots} program slots, 25 built-in criteria + {NUM_CUSTOM_SLOTS} custom slots")
    print(f"   Open in Excel or Google Sheets to get started!")


if __name__ == "__main__":
    main()
