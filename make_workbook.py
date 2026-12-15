"""Builds output/budget_vs_actual.xlsx. All figures stay as live Excel formulas."""
import numpy as np
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

BRANCHES = ["Fountain Square", "Elmler", "Ganjlik", "Port Baku"]
# code, name, type, monthly budget for an average branch
ACCOUNTS = [("4000", "Food sales", "Income", 21000), ("4100", "Drink sales", "Income", 15500),
            ("5000", "Ingredients", "Cost", 11800), ("5100", "Wages", "Cost", 9400),
            ("5200", "Rent", "Cost", 4800), ("5300", "Utilities", "Cost", 1300),
            ("5400", "Marketing", "Cost", 700)]
SIZE = dict(zip(BRANCHES, [1.25, 0.9, 1.0, 1.15]))
MONTHS = range(1, 7)


def budget_rows():
    for b in BRANCHES:
        for code, _, _, base in ACCOUNTS:
            for m in MONTHS:
                yield [b, m, code, round(base * SIZE[b], -1)]


def actual_rows(seed=12):
    rng = np.random.default_rng(seed)
    for b, m, code, plan in budget_rows():
        drift = 1.0
        if b == "Ganjlik" and code.startswith("4"):
            drift = 0.91
        if code == "5000" and m >= 4:
            drift = 1.09
        parts = 1 if code == "5200" else 3
        total = plan if code == "5200" else plan * drift * rng.normal(1, .045)
        for share in rng.dirichlet(np.ones(parts) * 8):
            yield [b, m, code, round(float(total * share), 2)]


def add_table(ws, name, header, rows, money_col):
    ws.append(header)
    for r in rows:
        ws.append(r)
    for cell in ws[money_col][1:]:
        cell.number_format = "#,##0.00"
    t = Table(displayName=name, ref=f"A1:{chr(64 + len(header))}{ws.max_row}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    for i, title in enumerate(header):
        ws.column_dimensions[chr(65 + i)].width = max(14, len(title) + 4)


def header_row(ws, row, titles):
    for col, title in enumerate(titles, 1):
        c = ws.cell(row, col, title)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E5F")
        c.alignment = Alignment(horizontal="center")


def build(path="output/budget_vs_actual.xlsx"):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    detail = wb.create_sheet("By account")
    actual = list(actual_rows())
    budget = list(budget_rows())
    add_table(wb.create_sheet("Actuals"), "tblActual", ["Branch", "Month", "Account", "Amount"], actual, "D")
    add_table(wb.create_sheet("Budget"), "tblBudget", ["Branch", "Month", "Account", "Amount"], budget, "D")
    ws = wb.create_sheet("Accounts")
    add_table(ws, "tblAccount", ["Account", "Name", "Type"], [list(a[:3]) for a in ACCOUNTS], "A")

    a_last, b_last = len(actual) + 1, len(budget) + 1
    rng = lambda sheet, col, last: f"{sheet}!${col}$2:${col}${last}"

    summary["A1"] = "Budget vs actual, AZN"
    summary["A1"].font = Font(bold=True, size=14)
    summary["A2"], summary["B2"] = "From month", 1
    summary["A3"], summary["B3"] = "To month", 6
    for c in ("B2", "B3"):
        summary[c].fill = PatternFill("solid", fgColor="FFF2CC")

    header_row(summary, 5, ["Branch", "Income budget", "Income actual", "Cost budget", "Cost actual",
                            "Profit budget", "Profit actual", "Variance", "Variance %", "Status"])

    def total(sheet, last, r, accounts):
        return (f'SUMIFS({rng(sheet, "D", last)},{rng(sheet, "A", last)},$A{r},'
                f'{rng(sheet, "B", last)},">="&$B$2,{rng(sheet, "B", last)},"<="&$B$3,'
                f'{rng(sheet, "C", last)},"{accounts}")')

    for r, branch in enumerate(BRANCHES, 6):
        summary.cell(r, 1, branch)
        # account codes are text: 4??? is income, 5??? is cost
        summary.cell(r, 2, "=" + total("Budget", b_last, r, "4*"))
        summary.cell(r, 3, "=" + total("Actuals", a_last, r, "4*"))
        summary.cell(r, 4, "=" + total("Budget", b_last, r, "5*"))
        summary.cell(r, 5, "=" + total("Actuals", a_last, r, "5*"))
        summary.cell(r, 6, f"=B{r}-D{r}")
        summary.cell(r, 7, f"=C{r}-E{r}")
        summary.cell(r, 8, f"=G{r}-F{r}")
        summary.cell(r, 9, f"=IF(F{r}=0,0,H{r}/ABS(F{r}))")
        summary.cell(r, 10, f'=IF(I{r}<=-0.1,"Act",IF(I{r}<0,"Watch","On plan"))')

    t = 6 + len(BRANCHES)
    summary.cell(t, 1, "Total").font = Font(bold=True)
    for col in "BCDEFGH":
        summary[f"{col}{t}"] = f"=SUM({col}6:{col}{t - 1})"
        summary[f"{col}{t}"].font = Font(bold=True)
    summary[f"I{t}"] = f"=IF(F{t}=0,0,H{t}/ABS(F{t}))"

    for row in summary.iter_rows(min_row=6, max_row=t, min_col=2, max_col=9):
        for c in row:
            c.number_format = "0.0%" if c.column == 9 else "#,##0;[Red]-#,##0"
    red = PatternFill("solid", bgColor="F4CCCC")
    summary.conditional_formatting.add(f"J6:J{t - 1}", CellIsRule(operator="equal", formula=['"Act"'], fill=red))
    for i, w in enumerate([18, 15, 15, 14, 14, 14, 14, 12, 12, 10]):
        summary.column_dimensions[chr(65 + i)].width = w

    chart = BarChart()
    chart.title = "Profit: budget and actual"
    chart.add_data(Reference(summary, min_col=6, max_col=7, min_row=5, max_row=t - 1), titles_from_data=True)
    chart.set_categories(Reference(summary, min_col=1, min_row=6, max_row=t - 1))
    chart.width, chart.height = 22, 9
    chart.x_axis.delete = chart.y_axis.delete = False
    summary.add_chart(chart, "A13")

    detail["A1"], detail["B1"] = "Branch", BRANCHES[0]
    detail["B1"].fill = PatternFill("solid", fgColor="FFF2CC")
    from openpyxl.worksheet.datavalidation import DataValidation
    pick = DataValidation(type="list", formula1=f'"{",".join(BRANCHES)}"')
    detail.add_data_validation(pick)
    pick.add("B1")
    header_row(detail, 3, ["Account", "Name", "Type", "Budget", "Actual", "Variance", "Favourable?"])
    for r, (code, *_) in enumerate(ACCOUNTS, 4):
        detail.cell(r, 1, code)
        for col, field in ((2, "Name"), (3, "Type")):
            detail.cell(r, col, f"=_xlfn.XLOOKUP($A{r},Accounts!$A$2:$A$8,Accounts!${'B' if field == 'Name' else 'C'}$2:${'B' if field == 'Name' else 'C'}$8)")
        for col, sheet, last in ((4, "Budget", b_last), (5, "Actuals", a_last)):
            detail.cell(r, col, f'=SUMIFS({rng(sheet, "D", last)},{rng(sheet, "A", last)},$B$1,'
                                f'{rng(sheet, "C", last)},$A{r},{rng(sheet, "B", last)},">="&Summary!$B$2,'
                                f'{rng(sheet, "B", last)},"<="&Summary!$B$3)')
            detail.cell(r, col).number_format = "#,##0"
        detail.cell(r, 6, f"=E{r}-D{r}").number_format = "#,##0;[Red]-#,##0"
        detail.cell(r, 7, f'=IF(IF(C{r}="Income",F{r},-F{r})>=0,"Yes","No")')
    for i, w in enumerate([12, 18, 10, 12, 12, 12, 14]):
        detail.column_dimensions[chr(65 + i)].width = w

    for sheet in (summary, detail):
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(path)


if __name__ == "__main__":
    build()
