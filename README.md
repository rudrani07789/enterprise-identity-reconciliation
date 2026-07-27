# Enterprise Identity Data Reconciliation & Risk Assessment

An Excel-based identity reconciliation model that compares a company's
**internal identity system of record** (One Identity Manager / Active
Directory export) against the **HR system of record** (Workday export) to
surface exactly the kind of access risk an IAM operations team is expected to
catch:

- **Orphan accounts** — still enabled in the internal system after HR has
  marked the employee Terminated (the highest-severity finding: standing
  access after offboarding)
- **Department mismatches** — the internal system record was never updated
  after an employee moved teams (a stalled Joiner-Mover-Leaver "Mover" sync)
- **Unmatched accounts** — accounts in the internal system with no
  corresponding HR record at all (service/contractor accounts needing an
  owner)

## Why this exists

This mirrors the identity data reconciliation and JML governance auditing I
do at TCS day to day — reconciling Workday → One Identity Manager → Active
Directory — rebuilt here against simulated data so the model, formulas, and
executive reporting are fully inspectable in a public portfolio.

## Files

| File | What it is |
|---|---|
| `data/internal_system_users.csv` | Simulated export from the internal identity system (494 accounts) |
| `data/hr_database.csv` | Simulated HR system of record (480 employees) |
| `Enterprise_Identity_Reconciliation_Model.xlsx` | The reconciliation workbook (see below) |
| `Executive_Summary_Deck.pptx` | 3-slide executive summary of findings & recommendations |
| `generate_source_data.py` | Regenerates the two source CSVs with a fixed random seed |
| `build_workbook.py` | Rebuilds the Excel workbook from the source CSVs |

## Inside the workbook

1. **Internal_System_Users** / **HR_Database** — the two raw source tables
2. **Reconciliation** — every system account looked up against HR via
   `VLOOKUP` and `INDEX`/`MATCH`, with formula-driven flags:
   - `HR Match Found`, `Department Mismatch`, `Orphan Account Risk`
   - Conditional formatting highlights orphan risks (red) and mismatches/unmatched (yellow) directly in the grid
3. **Dashboard** — KPI cards, a `SUMIFS`/`COUNTIFS`-driven department
   breakdown table (a pivot-style summary built with formulas so it's
   portable to any spreadsheet tool), a bar chart of orphan risk by
   department, and a pie chart of overall reconciliation outcomes

**On the "Power BI" tooling:** the Dashboard sheet uses Excel's native
Power Pivot-style formula engine (`SUMIFS`/`COUNTIFS` against the raw tables,
the same modeling approach Power BI's engine uses under the hood) so the
whole model is self-contained in one `.xlsx` with no external BI tool
required to view it. To reproduce it natively in **Power BI Desktop**:
import both CSVs under *Get Data*, relate them on `EmployeeID` / `UserID`,
and rebuild the three flag columns as calculated DAX columns — the exact
same logic already written out as Excel formulas in the Reconciliation
sheet.

## Current findings (this run)

| Metric | Value |
|---|---|
| Total system accounts | 494 |
| Orphan account risks | 2 (0.4%) |
| Department mismatches | 39 |
| Accounts with no HR match | 14 |
| Top mismatch departments | Marketing (7), Sales (6), Procurement (6) |

## Regenerating

```bash
pip install openpyxl pandas
python generate_source_data.py   # refreshes data/*.csv
python build_workbook.py         # rebuilds the .xlsx from the CSVs
```

## Tech

Microsoft Excel (formulas, conditional formatting, pivot-style dashboard,
charts), Python (`openpyxl`) for reproducible workbook generation,
PowerPoint for the executive summary deck.
