"""
build_workbook.py

Builds Enterprise_Identity_Reconciliation_Model.xlsx from the two source CSVs.

Sheets:
  1. Internal_System_Users  - raw export from One Identity Manager / AD
  2. HR_Database            - raw export from Workday
  3. Reconciliation         - INDEX/MATCH + VLOOKUP lookups, risk flags,
                              conditional formatting on orphan accounts /
                              department mismatches
  4. Dashboard              - KPI summary + pivot-style SUMIFS/COUNTIFS
                              breakdowns with bar & pie charts

Run: python build_workbook.py
(then: python /mnt/skills/public/xlsx/scripts/recalc.py Enterprise_Identity_Reconciliation_Model.xlsx)
"""
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

FONT_NAME = "Arial"
NAVY = "1F3864"
LIGHT_BLUE = "D9E1F2"
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT_NAME, bold=True, color=NAVY, size=16)
LABEL_FONT = Font(name=FONT_NAME, bold=True, size=11)
BODY_FONT = Font(name=FONT_NAME, size=10.5)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read_csv(path):
    with open(path, newline="") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
        return list(reader.fieldnames), rows


def write_table(ws, headers, rows, start_row=1, freeze=True):
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    for r, row in enumerate(rows, start=start_row + 1):
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c, value=row[h])
            cell.font = BODY_FONT
            cell.border = BORDER
    for c, h in enumerate(headers, start=1):
        width = max(len(h), *(len(str(row[h])) for row in rows)) + 3
        ws.column_dimensions[get_column_letter(c)].width = min(width, 32)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{start_row + len(rows)}"


wb = Workbook()

# ---------------------------------------------------------------- Sheet 1 --
sys_headers, sys_rows = read_csv("data/internal_system_users.csv")
ws_sys = wb.active
ws_sys.title = "Internal_System_Users"
write_table(ws_sys, sys_headers, sys_rows)
n_sys = len(sys_rows)

# ---------------------------------------------------------------- Sheet 2 --
hr_headers, hr_rows = read_csv("data/hr_database.csv")
ws_hr = wb.create_sheet("HR_Database")
write_table(ws_hr, hr_headers, hr_rows)
n_hr = len(hr_rows)

# ---------------------------------------------------------------- Sheet 3 --
ws_rec = wb.create_sheet("Reconciliation")
rec_headers = [
    "UserID", "Full Name", "System Department", "Account Status",
    "Source System", "HR Match Found", "HR Employment Status",
    "HR Department", "Department Mismatch", "Orphan Account Risk",
]
for c, h in enumerate(rec_headers, start=1):
    cell = ws_rec.cell(row=1, column=c, value=h)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER
ws_rec.row_dimensions[1].height = 30

for i in range(n_sys):
    r = i + 2
    ws_rec.cell(row=r, column=1, value=f"=Internal_System_Users!A{r}")       # UserID
    ws_rec.cell(row=r, column=2, value=f"=Internal_System_Users!B{r}")       # Full Name
    ws_rec.cell(row=r, column=3, value=f"=Internal_System_Users!C{r}")       # System Dept
    ws_rec.cell(row=r, column=4, value=f"=Internal_System_Users!E{r}")       # Account Status
    ws_rec.cell(row=r, column=5, value=f"=Internal_System_Users!F{r}")       # Source System

    hr_rng = f"HR_Database!$A$2:$A${n_hr + 1}"
    # HR Match Found - INDEX/MATCH existence check
    ws_rec.cell(row=r, column=6,
                value=f'=IF(ISNA(MATCH(A{r},{hr_rng},0)),"No Match","Matched")')
    # HR Employment Status - VLOOKUP
    ws_rec.cell(row=r, column=7,
                value=f'=IFERROR(VLOOKUP(A{r},HR_Database!$A$2:$G${n_hr + 1},5,FALSE),"-")')
    # HR Department - INDEX/MATCH
    ws_rec.cell(row=r, column=8,
                value=f'=IFERROR(INDEX(HR_Database!$C$2:$C${n_hr + 1},'
                      f'MATCH(A{r},HR_Database!$A$2:$A${n_hr + 1},0)),"-")')
    # Department Mismatch flag
    ws_rec.cell(row=r, column=9,
                value=f'=IF(F{r}="No Match","N/A",IF(C{r}<>H{r},"Mismatch","OK"))')
    # Orphan Account Risk flag
    ws_rec.cell(row=r, column=10,
                value=f'=IF(AND(F{r}="Matched",G{r}="Terminated",D{r}="Active"),'
                      f'"ORPHAN RISK","OK")')

    for c in range(1, 11):
        ws_rec.cell(row=r, column=c).font = BODY_FONT
        ws_rec.cell(row=r, column=c).border = BORDER

last_rec_row = n_sys + 1
for c, h in enumerate(rec_headers, start=1):
    ws_rec.column_dimensions[get_column_letter(c)].width = max(16, len(h) + 2)
ws_rec.column_dimensions["B"].width = 20
ws_rec.freeze_panes = "A2"
ws_rec.auto_filter.ref = f"A1:J{last_rec_row}"

# Conditional formatting
ws_rec.conditional_formatting.add(
    f"J2:J{last_rec_row}",
    FormulaRule(formula=['$J2="ORPHAN RISK"'], fill=RED_FILL, font=Font(name=FONT_NAME, bold=True, color="9C0006")),
)
ws_rec.conditional_formatting.add(
    f"I2:I{last_rec_row}",
    FormulaRule(formula=['$I2="Mismatch"'], fill=YELLOW_FILL),
)
ws_rec.conditional_formatting.add(
    f"F2:F{last_rec_row}",
    FormulaRule(formula=['$F2="No Match"'], fill=YELLOW_FILL),
)

# A note documenting the assumption/logic for the reader
ws_rec.cell(row=1, column=12, value="Legend").font = LABEL_FONT
ws_rec.cell(row=2, column=12, value="ORPHAN RISK = system account still Active after HR marked the employee Terminated").font = BODY_FONT
ws_rec.cell(row=3, column=12, value="Mismatch = system Department differs from the HR system of record (JML sync drift)").font = BODY_FONT
ws_rec.cell(row=4, column=12, value="No Match = account exists in the system with no corresponding HR record").font = BODY_FONT
ws_rec.column_dimensions["L"].width = 70

# ---------------------------------------------------------------- Sheet 4 --
ws_dash = wb.create_sheet("Dashboard")
ws_dash.sheet_view.showGridLines = False

ws_dash["B2"] = "Enterprise Identity Reconciliation \u2014 Executive Dashboard"
ws_dash["B2"].font = TITLE_FONT
ws_dash["B3"] = "Source: Internal_System_Users vs. HR_Database  |  Refresh by re-running generate_source_data.py"
ws_dash["B3"].font = Font(name=FONT_NAME, italic=True, size=9, color="7F7F7F")

# --- KPI cards (row 5-7) ---
kpis = [
    ("Total System Accounts", f"=COUNTA(Internal_System_Users!A2:A{n_sys + 1})"),
    ("Orphan Account Risks", f'=COUNTIF(Reconciliation!J2:J{last_rec_row},"ORPHAN RISK")'),
    ("Department Mismatches", f'=COUNTIF(Reconciliation!I2:I{last_rec_row},"Mismatch")'),
    ("Accounts With No HR Match", f'=COUNTIF(Reconciliation!F2:F{last_rec_row},"No Match")'),
]
col = 2
for label, formula in kpis:
    ws_dash.cell(row=5, column=col, value=label).font = Font(name=FONT_NAME, bold=True, size=9, color="FFFFFF")
    ws_dash.cell(row=5, column=col).fill = HEADER_FILL
    ws_dash.cell(row=5, column=col).alignment = Alignment(horizontal="center", wrap_text=True)
    ws_dash.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
    val_cell = ws_dash.cell(row=6, column=col, value=formula)
    val_cell.font = Font(name=FONT_NAME, bold=True, size=20, color=NAVY)
    val_cell.alignment = Alignment(horizontal="center")
    ws_dash.merge_cells(start_row=6, start_column=col, end_row=7, end_column=col + 1)
    col += 2

ws_dash.cell(row=9, column=2,
             value=f'="Orphan Risk Rate:  "&TEXT(D6/B6,"0.0%")&"   of all system accounts"')
ws_dash.cell(row=9, column=2).font = Font(name=FONT_NAME, italic=True, size=10.5, color="9C0006")

# --- Department breakdown table (SUMIFS/COUNTIFS = pivot-style summary) ---
ws_dash["B12"] = "Orphan Accounts & Mismatches by Department"
ws_dash["B12"].font = LABEL_FONT
dept_header_row = 13
headers = ["Department", "Total Accounts", "Orphan Risks", "Mismatches"]
for c, h in enumerate(headers, start=2):
    cell = ws_dash.cell(row=dept_header_row, column=c, value=h)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = BORDER

departments = sorted(set(row["Department"] for row in hr_rows))
for i, dept in enumerate(departments):
    r = dept_header_row + 1 + i
    ws_dash.cell(row=r, column=2, value=dept).font = BODY_FONT
    ws_dash.cell(row=r, column=3,
                 value=f'=COUNTIF(Reconciliation!$C$2:$C${last_rec_row},B{r})').font = BODY_FONT
    ws_dash.cell(row=r, column=4,
                 value=f'=COUNTIFS(Reconciliation!$C$2:$C${last_rec_row},B{r},'
                       f'Reconciliation!$J$2:$J${last_rec_row},"ORPHAN RISK")').font = BODY_FONT
    ws_dash.cell(row=r, column=5,
                 value=f'=COUNTIFS(Reconciliation!$C$2:$C${last_rec_row},B{r},'
                       f'Reconciliation!$I$2:$I${last_rec_row},"Mismatch")').font = BODY_FONT
    for c in range(2, 6):
        ws_dash.cell(row=r, column=c).border = BORDER

dept_last_row = dept_header_row + len(departments)
ws_dash.column_dimensions["B"].width = 22
for col_letter in ["C", "D", "E"]:
    ws_dash.column_dimensions[col_letter].width = 15

# --- Bar chart: orphan risks by department ---
bar = BarChart()
bar.type = "col"
bar.title = "Orphan Account Risk by Department"
bar.y_axis.title = "Orphan Risk Count"
bar.style = 10
cats = Reference(ws_dash, min_col=2, min_row=dept_header_row + 1, max_row=dept_last_row)
data = Reference(ws_dash, min_col=4, min_row=dept_header_row, max_row=dept_last_row)
bar.add_data(data, titles_from_data=True)
bar.set_categories(cats)
bar.width = 18
bar.height = 8.5
ws_dash.add_chart(bar, "G13")

# --- Pie chart: overall risk composition ---
ws_dash["B36"] = "Reconciliation Outcome Composition"
ws_dash["B36"].font = LABEL_FONT
pie_header_row = 37
ws_dash.cell(row=pie_header_row, column=2, value="Outcome")
ws_dash.cell(row=pie_header_row, column=3, value="Count")
ws_dash.cell(row=pie_header_row + 1, column=2, value="OK")
ws_dash.cell(row=pie_header_row + 1, column=3,
             value=f'=COUNTIFS(Reconciliation!$I$2:$I${last_rec_row},"OK",Reconciliation!$J$2:$J${last_rec_row},"OK")')
ws_dash.cell(row=pie_header_row + 2, column=2, value="Orphan Risk")
ws_dash.cell(row=pie_header_row + 2, column=3,
             value=f'=COUNTIF(Reconciliation!$J$2:$J${last_rec_row},"ORPHAN RISK")')
ws_dash.cell(row=pie_header_row + 3, column=2, value="Department Mismatch")
ws_dash.cell(row=pie_header_row + 3, column=3,
             value=f'=COUNTIFS(Reconciliation!$I$2:$I${last_rec_row},"Mismatch",Reconciliation!$J$2:$J${last_rec_row},"OK")')
ws_dash.cell(row=pie_header_row + 4, column=2, value="No HR Match")
ws_dash.cell(row=pie_header_row + 4, column=3,
             value=f'=COUNTIF(Reconciliation!$F$2:$F${last_rec_row},"No Match")')
for rr in range(pie_header_row, pie_header_row + 5):
    for cc in (2, 3):
        ws_dash.cell(row=rr, column=cc).font = BODY_FONT
        ws_dash.cell(row=rr, column=cc).border = BORDER

pie = PieChart()
pie.title = "Reconciliation Outcomes"
pie_cats = Reference(ws_dash, min_col=2, min_row=pie_header_row + 1, max_row=pie_header_row + 4)
pie_data = Reference(ws_dash, min_col=3, min_row=pie_header_row, max_row=pie_header_row + 4)
pie.add_data(pie_data, titles_from_data=True)
pie.set_categories(pie_cats)
pie.width = 11
pie.height = 8
ws_dash.add_chart(pie, "B41")

wb.move_sheet("Dashboard", offset=-3)  # put Dashboard first
wb.save("Enterprise_Identity_Reconciliation_Model.xlsx")
print("Workbook written: Enterprise_Identity_Reconciliation_Model.xlsx")
