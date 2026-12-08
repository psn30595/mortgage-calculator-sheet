"""Build Mortgage_Calculator.xlsx: a formula-driven mortgage tracker for Google Sheets.

Everything in the generated file is a live formula, so after importing it into
Google Sheets (File -> Import) no code is needed: edit a yellow cell and all
tables, figures and charts update.

Run:  python build_sheet.py            -> writes Mortgage_Calculator.xlsx
"""

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference, ScatterChart, Series
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT = Path(__file__).parent / "Mortgage_Calculator.xlsx"
LOAN_TAB = "Home loan"
MAX_MONTHS = 600  # 50 years; rows after the loan ends stay blank
MAX_YEARS = MAX_MONTHS // 12
MAX_LOANS = 20    # rows on the overview tab

MODE_EMI = "Reduce EMI (same tenure)"
MODE_TENURE = "Reduce tenure (same EMI)"

# ---------------------------------------------------------------- Layout
# Inputs (column B)
NAME, CURRENCY, AMOUNT, RATE, YEARS, MONTHS, FIRST_EMI, MODE, THRESHOLD, EXTRA = (
    f"$B${r}" for r in range(5, 15)
)
# Key figures (column B)
N_MONTHS, N_PAID, N_BASE = "$B$17", "$B$18", "$B$19"

# Schedule: one "start" row (month 0) followed by MAX_MONTHS month rows.
TITLE_ROW, HEADER_ROW, START = 59, 60, 61
FIRST, LAST = START + 1, START + MAX_MONTHS

SCHEDULE_COLUMNS = [  # (column, header, width)
    ("A", "Month", 34),
    ("B", "Date", 16),
    ("C", "Status", 13),
    ("D", "Rate change (%) ✏️", 15),
    ("E", "New remaining term (months) ✏️", 17),
    ("F", "Overpayment ✏️", 15),
    ("G", "Rate (%)", 15),
    ("H", "Opening balance", 15),
    ("I", "EMI", 15),
    ("J", "Principal", 15),
    ("K", "Interest", 15),
    ("L", "Extra paid", 15),
    ("M", "Closing balance", 16),
    ("N", "Year", 11),
    ("O", "Planned last month", 14),
]
INPUT_COLUMNS = ("D", "E", "F")
# Helper columns used by the formulas (kept visible so charts can read them).
HELPER_COLUMNS = [
    ("AA", "m"),
    ("AB", "Effective rate"),
    ("AC", "Planned end"),
    ("AD", "Scheduled EMI"),
    ("AE", "Base active"),
    ("AF", "Base EMI"),
    ("AG", "Base interest"),
    ("AH", "Base principal"),
    ("AI", "Base closing"),
    ("AJ", "Base balance (chart)"),
]

# ---------------------------------------------------------------- Styles
BLUE, YELLOW, GREY = "2E86DE", "FFF59D", "EAECEE"
TITLE_FONT = Font(bold=True, size=18)
SECTION_FONT = Font(bold=True, size=12, color=BLUE)
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
INPUT_FILL = PatternFill("solid", fgColor=YELLOW)
CALC_FILL = PatternFill("solid", fgColor=GREY)
TILE_FILL = PatternFill("solid", fgColor="F4F6F7")
TILE_LABEL_FONT = Font(size=9, color="566573")
TILE_VALUE_FONT = Font(bold=True, size=15)
HELPER_FONT = Font(color="ABB2B9", size=9)
THIN = Side(style="thin", color="D5D8DC")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

MONEY = "#,##0.00"
PERCENT = '0.00"%"'
DATE_LONG = "dd mmm yyyy"
DATE_SHORT = "mmm yyyy"


def rng(col: str) -> str:
    """Absolute range of a schedule column over all month rows."""
    return f"${col}${FIRST}:${col}${LAST}"


# ================================================================ Loan tab
def build_loan_tab(ws) -> None:
    ws.title = LOAN_TAB
    ws.sheet_properties.tabColor = BLUE
    for col, _, width in SCHEDULE_COLUMNS:
        ws.column_dimensions[col].width = width
    for col in "PQRSTU":
        ws.column_dimensions[col].width = 15
    ws.column_dimensions["V"].width = 20
    ws.column_dimensions["W"].width = 16

    ws["A1"] = f'="🏠 Mortgage Calculator · "&{NAME}'
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Yellow cells are inputs; everything else updates automatically. Add overpayments, "
                f"rate changes and term changes in the yellow columns of the schedule (row {HEADER_ROW}).")
    ws["A2"].font = Font(italic=True, color="566573")

    build_inputs(ws)
    build_tiles(ws)
    build_yearly(ws)
    build_chart_data(ws)
    build_schedule(ws)
    build_charts(ws)


def build_inputs(ws) -> None:
    ws["A4"] = "LOAN DETAILS"
    ws["A4"].font = SECTION_FONT
    inputs = [  # (label, value, number format)
        ("Loan name", LOAN_TAB, None),
        ("Currency", "₹", None),
        ("Loan amount", 5_000_000, MONEY),
        ("Starting interest rate (% per year)", 8.5, PERCENT),
        ("Tenure (years)", 20, "0"),
        ("Tenure (months)", f"={YEARS}*12", "0"),
        ("First EMI date", date(date.today().year - 1, date.today().month, 1), DATE_LONG),
        ("After an overpayment", MODE_EMI, None),
        ("Recalculate EMI only if overpayment is more than", 1000, MONEY),
        ("Extra payment every month", 0, MONEY),
    ]
    for row, (label, value, fmt) in enumerate(inputs, start=5):
        ws.cell(row, 1, label)
        cell = ws.cell(row, 2, value)
        cell.fill = CALC_FILL if row == 10 else INPUT_FILL
        cell.border = BOX
        cell.alignment = Alignment(horizontal="right")
        if fmt:
            cell.number_format = fmt

    ws["A16"] = "KEY FIGURES (calculated)"
    ws["A16"].font = SECTION_FONT
    key_figures = [
        ("Months to repay", f"=MAX({rng('A')})"),
        ("EMIs paid so far", f'=COUNTIFS({rng("B")},"<="&TODAY())'),
        ("Months without overpayments", f"=SUM({rng('AE')})"),
    ]
    for row, (label, formula) in enumerate(key_figures, start=17):
        ws.cell(row, 1, label)
        cell = ws.cell(row, 2, formula)
        cell.fill, cell.border, cell.number_format = CALC_FILL, BOX, "0"
    ws["A20"] = (f'=IF(N(M{LAST})>0.005,"⚠️ The loan runs longer than {MAX_MONTHS} months; '
                 f'only the first {MAX_MONTHS} are shown.","")')
    ws["A20"].font = Font(bold=True, color="C0392B")

    add_validation(ws, "list", "B6", formula1='"₹,$,£,€"')
    add_validation(ws, "decimal", "B7", operator="greaterThan", formula1="0")
    add_validation(ws, "decimal", "B8", operator="between", formula1="0", formula2="50")
    add_validation(ws, "whole", "B9", operator="between", formula1="1", formula2=str(MAX_YEARS))
    add_validation(ws, "date", "B11", operator="greaterThan", formula1="1")
    add_validation(ws, "list", "B12", formula1=f'"{MODE_EMI},{MODE_TENURE}"')
    add_validation(ws, "decimal", "B13:B14", operator="greaterThanOrEqual", formula1="0")


def add_validation(ws, kind: str, cells: str, **kwargs) -> None:
    dv = DataValidation(type=kind, allow_blank=True, showErrorMessage=True, **kwargs)
    dv.add(cells)
    ws.add_data_validation(dv)


def tile(ws, row: int, col: int, label: str, value: str, fmt: str | None = MONEY) -> None:
    """A 3-column-wide tile: small label on top, big value below."""
    for r, content, font in ((row, label, TILE_LABEL_FONT), (row + 1, value, TILE_VALUE_FONT)):
        ws.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 2)
        cell = ws.cell(r, col, content)
        cell.font, cell.alignment = font, CENTER
        for c in range(col, col + 3):
            ws.cell(r, c).fill = TILE_FILL
            ws.cell(r, c).border = Border(
                left=THIN if c == col else None, right=THIN if c == col + 2 else None,
                top=THIN if r == row else None, bottom=THIN if r == row + 1 else None,
            )
    if fmt:
        ws.cell(row + 1, col).number_format = fmt
    ws.row_dimensions[row + 1].height = 28


def years_months(expr: str) -> str:
    return f'INT({expr}/12)&"y "&MOD({expr},12)&"m"'


def build_tiles(ws) -> None:
    D, G, J = 4, 7, 10
    cur = f'" ("&{CURRENCY}&")"'
    saved = f"({N_BASE}-{N_MONTHS})"

    ws["D4"] = "SUMMARY"
    ws["D4"].font = SECTION_FONT
    tile(ws, 5, D, f'="Starting EMI"&{cur}', f"=$AD${START}")
    tile(ws, 5, G, f'="Total interest"&{cur}', f"=SUM({rng('K')})")
    tile(ws, 5, J, f'="Total amount payable"&{cur}', f"=SUM({rng('I')})+SUM({rng('L')})")
    tile(ws, 7, D, f'="Total overpayment"&{cur}', f"=SUM({rng('L')})")
    tile(ws, 7, G, f'="Interest without overpayments"&{cur}', f"=SUM({rng('AG')})")
    tile(ws, 7, J, f'="Interest saved by overpayments"&{cur}', f"=SUM({rng('AG')})-SUM({rng('K')})")
    tile(ws, 9, D, f'="Final EMI"&{cur}', f"=IF({N_MONTHS}>0,INDEX({rng('I')},{N_MONTHS}),0)")
    tile(ws, 9, G, "Loan closes in",
         f'=IF({N_MONTHS}=0,"",{years_months(N_MONTHS)}'
         f'&IF({saved}>0," ("&{years_months(saved)}&" earlier)",""))', fmt=None)
    tile(ws, 9, J, "Loan closes on", f"=EDATE({FIRST_EMI},{N_MONTHS}-1)", fmt=DATE_LONG)

    share = f"IF({N_MONTHS}>0,{N_PAID}/{N_MONTHS},0)"
    ws["D12"] = '="📍 WHERE YOU ARE TODAY ("&TEXT(TODAY(),"dd mmm yyyy")&")"'
    ws["D12"].font = SECTION_FONT
    ws.merge_cells("D13:L13")
    ws["D13"] = f'=REPT("█",ROUND({share}*40,0))&REPT("░",40-ROUND({share}*40,0))'
    ws["D13"].font = Font(size=12, color=BLUE)
    ws["D13"].alignment = Alignment(horizontal="center")
    ws.merge_cells("D14:L14")
    ws["D14"] = f'={N_PAID}&" of "&{N_MONTHS}&" EMIs paid ("&TEXT({share},"0%")&")"'
    ws["D14"].alignment = Alignment(horizontal="center")

    has_next = f"{N_PAID}<{N_MONTHS}"
    nxt = f"{N_PAID}+1"
    tile(ws, 15, D, f'="Interest paid so far"&{cur}',
         f'=SUMIFS({rng("K")},{rng("B")},"<="&TODAY())')
    tile(ws, 15, G, f'="Interest still to pay"&{cur}', "=G6-D16")
    tile(ws, 15, J,
         f'=IF({has_next},"Next EMI · "&TEXT(INDEX({rng("B")},{nxt}),"mmm yyyy")&" @ "'
         f'&TEXT(INDEX({rng("G")},{nxt}),"0.00")&"%"&{cur},"Next EMI")',
         f'=IF({has_next},INDEX({rng("I")},{nxt}),"Loan closed 🎉")')
    tile(ws, 17, D, f'="Principal paid so far"&{cur}',
         f'=SUMIFS({rng("J")},{rng("B")},"<="&TODAY())+SUMIFS({rng("L")},{rng("B")},"<="&TODAY())')
    tile(ws, 17, G, f'="Outstanding principal"&{cur}', f"={AMOUNT}-D18")
    remaining = f"({N_MONTHS}-{N_PAID})"
    tile(ws, 17, J, "EMIs remaining", f'={remaining}&" ("&{years_months(remaining)}&")"', fmt=None)


def build_yearly(ws) -> None:
    ws["N3"] = "📆 YEARLY SUMMARY"
    ws["N3"].font = SECTION_FONT
    headers = ["Year", "Rate (%) at year end", "Total EMI paid", "Principal", "Interest",
               "Overpayment", "Closing balance"]
    for i, header in enumerate(headers):
        cell = ws.cell(4, 14 + i, header)
        cell.font, cell.fill, cell.alignment = HEADER_FONT, HEADER_FILL, CENTER
    ws.row_dimensions[4].height = 30

    for y in range(1, MAX_YEARS + 1):
        r = 4 + y
        blank = f'$N{r}=""'
        last_month = f"MIN({y * 12},{N_MONTHS})"
        ws[f"N{r}"] = f'=IF({y}<=MAX({rng("N")}),{y},"")'
        ws[f"O{r}"] = f'=IF({blank},"",INDEX({rng("G")},{last_month}))'
        for col, src in zip("PQRS", "IJKL", strict=True):
            ws[f"{col}{r}"] = f'=IF({blank},"",SUMIFS({rng(src)},{rng("N")},{y}))'
        ws[f"T{r}"] = f'=IF({blank},"",INDEX({rng("M")},{last_month}))'
        ws[f"O{r}"].number_format = PERCENT
        for col in "PQRST":
            ws[f"{col}{r}"].number_format = MONEY


def build_chart_data(ws) -> None:
    ws["V3"] = "Chart data (used by the charts)"
    ws["V3"].font = HELPER_FONT
    rows = [
        ("Principal paid", "=D18"),
        ("Principal remaining", "=G18"),
        ("Interest paid", "=D16"),
        ("Interest remaining", "=G16"),
    ]
    for r, (label, formula) in enumerate(rows, start=5):
        ws[f"V{r}"], ws[f"W{r}"] = label, formula
        ws[f"W{r}"].number_format = MONEY
    # Two points forming a vertical "Today" line on the balance chart.
    ws["V10"], ws["W10"] = "Today line: month", "balance"
    ws["V11"], ws["W11"] = f"={N_PAID}+0.5", 0
    ws["V12"], ws["W12"] = f"={N_PAID}+0.5", f"={AMOUNT}"
    for cell in ("V10", "W10"):
        ws[cell].font = HELPER_FONT


def build_schedule(ws) -> None:
    ws[f"A{TITLE_ROW}"] = (
        "📅 MONTHLY SCHEDULE  ·  ✏️ Type in the yellow columns:  Rate change (%) = new rate from that "
        "month  ·  New remaining term = months left from that month (e.g. 60 = finish in 5 years)  ·  "
        "Overpayment = extra paid that month"
    )
    ws[f"A{TITLE_ROW}"].font = SECTION_FONT

    for col, header, _ in SCHEDULE_COLUMNS:
        cell = ws[f"{col}{HEADER_ROW}"]
        cell.value = header
        is_input = col in INPUT_COLUMNS
        cell.font = Font(bold=True, color="000000" if is_input else "FFFFFF")
        cell.fill = INPUT_FILL if is_input else HEADER_FILL
        cell.alignment, cell.border = CENTER, BOX
    ws.row_dimensions[HEADER_ROW].height = 45
    for col, header in HELPER_COLUMNS:
        ws[f"{col}{HEADER_ROW}"] = header
        ws[f"{col}{HEADER_ROW}"].font = HELPER_FONT
        ws.column_dimensions[col].width = 12
    ws[f"AA{TITLE_ROW}"] = "Helper columns used by the formulas - please don't edit"
    ws[f"AA{TITLE_ROW}"].font = HELPER_FONT

    write_start_row(ws)
    for r in range(FIRST, LAST + 1):
        write_month_row(ws, r)
    add_schedule_formatting(ws)


def write_start_row(ws) -> None:
    s = START
    values = {
        "A": 0, "C": "Start", "G": f"={RATE}", "M": f"={AMOUNT}", "L": 0, "O": f"={MONTHS}",
        "AA": 0, "AB": f"={RATE}", "AC": f"={MONTHS}",
        "AD": f"=PMT({RATE}/1200,{MONTHS},-{AMOUNT})",
        "AE": 1, "AF": f"=AD{s}", "AI": f"={AMOUNT}", "AJ": f"={AMOUNT}",
    }
    for col, value in values.items():
        ws[f"{col}{s}"] = value
    for col, _, _ in SCHEDULE_COLUMNS:
        ws[f"{col}{s}"].fill = CALC_FILL
        ws[f"{col}{s}"].font = Font(bold=True)
    ws[f"G{s}"].number_format = PERCENT
    ws[f"M{s}"].number_format = MONEY


def write_month_row(ws, r: int) -> None:
    p = r - 1  # previous row
    m = r - START
    active = f'$A{r}=""'
    mode_emi = f'{MODE}="{MODE_EMI}"'
    remaining = f"MAX(1,AC{r}-AA{r}+1)"

    def pmt(months: str, balance: str) -> str:
        return f"PMT(AB{r}/1200,{months},-{balance})"

    # Months the current EMI still needs at the old rate (keeps the end date in tenure mode).
    months_left = f"IFERROR(ROUNDUP(NPER(AB{p}/1200,-AD{p},H{r})-1E-9,0),1000000)"
    scheduled_emi = (
        f"IF(E{r}<>\"\",{pmt(remaining, f'H{r}')},"
        f"IF(AB{r}<>AB{p},IF({mode_emi},{pmt(remaining, f'H{r}')},{pmt(months_left, f'H{r}')}),"
        f"IF(AND({mode_emi},N(L{p})>{THRESHOLD}),{pmt(remaining, f'H{r}')},AD{p})))"
    )

    formulas = {
        # Visible schedule (blank once the loan is repaid)
        "A": f'=IF(AND(ISNUMBER(A{p}),N(M{p})>0.005),AA{r},"")',
        "B": f'=IF({active},"",EDATE({FIRST_EMI},A{r}-1))',
        "C": f'=IF({active},"",IF(B{r}<=TODAY(),"✅ Paid","Upcoming"))',
        "G": f'=IF({active},"",AB{r})',
        "H": f'=IF({active},"",M{p})',
        "I": f'=IF({active},"",J{r}+K{r})',
        "J": f'=IF({active},"",MIN(AD{r}-K{r},H{r}))',
        "K": f'=IF({active},"",H{r}*G{r}/1200)',
        "L": f'=IF({active},"",MIN(N(F{r})+{EXTRA},H{r}-J{r}))',
        "M": f'=IF({active},"",MAX(H{r}-J{r}-L{r},0))',
        "N": f'=IF({active},"",INT((A{r}-1)/12)+1)',
        "O": f'=IF({active},"",AC{r})',
        # Helpers
        "AA": m,
        "AB": f'=IF(D{r}<>"",D{r},AB{p})',
        "AC": f'=IF(E{r}<>"",AA{r}+E{r}-1,AC{p})',
        "AD": f'=IF({active},"",{scheduled_emi})',
        # Baseline: same loan, same rate/term changes, no overpayments
        "AE": f"=IF(AND(AE{p}=1,AI{p}>0.005),1,0)",
        "AF": (f'=IF(AE{r}=0,0,IF(OR(E{r}<>"",AB{r}<>AB{p}),'
               f"PMT(AB{r}/1200,{remaining},-AI{p}),AF{p}))"),
        "AG": f"=IF(AE{r}=0,0,AI{p}*AB{r}/1200)",
        "AH": f"=IF(AE{r}=0,0,MIN(AF{r}-AG{r},AI{p}))",
        "AI": f"=IF(AE{r}=0,0,AI{p}-AH{r})",
        "AJ": f'=IF(AE{r}=1,AI{r},"")',
    }
    for col, value in formulas.items():
        ws[f"{col}{r}"] = value

    ws[f"B{r}"].number_format = DATE_SHORT
    for col in ("D", "G"):
        ws[f"{col}{r}"].number_format = PERCENT
    for col in ("F", "H", "I", "J", "K", "L", "M"):
        ws[f"{col}{r}"].number_format = MONEY
    for col, _ in HELPER_COLUMNS:
        ws[f"{col}{r}"].font = HELPER_FONT


def add_schedule_formatting(ws) -> None:
    table = f"A{FIRST}:O{LAST}"
    rules = [  # first match wins in Google Sheets, so most specific first
        (table, f'$D{FIRST}<>""', "FDEBD0"),              # rate change: orange
        (table, f'$E{FIRST}<>""', "E8DAEF"),              # term change: purple
        (table, f"N($F{FIRST})>0", "D5F5E3"),             # overpayment: green
        (f"D{FIRST}:F{LAST}", f'$A{FIRST}<>""', YELLOW),  # editable cells: yellow
        (table, f'$C{FIRST}="✅ Paid"', "F2F3F4"),         # paid months: light grey
    ]
    for cells, formula, color in rules:
        ws.conditional_formatting.add(
            cells, FormulaRule(formula=[formula], fill=PatternFill("solid", bgColor=color),
                               stopIfTrue=True))

    add_validation(ws, "decimal", f"D{FIRST}:D{LAST}", operator="between", formula1="0", formula2="50")
    add_validation(ws, "whole", f"E{FIRST}:E{LAST}", operator="between",
                   formula1="1", formula2=str(MAX_MONTHS))
    add_validation(ws, "decimal", f"F{FIRST}:F{LAST}", operator="greaterThanOrEqual", formula1="0")


def build_charts(ws) -> None:
    def ref(col: str, first: int, last: int) -> Reference:
        c = ws[f"{col}1"].column
        return Reference(ws, min_col=c, min_row=first, max_row=last)

    def scatter(title: str, y_title: str) -> ScatterChart:
        chart = ScatterChart()
        chart.title, chart.style = title, 13
        chart.x_axis.title, chart.y_axis.title = "Month", y_title
        chart.x_axis.delete = chart.y_axis.delete = False
        chart.legend.position = "b"
        chart.height, chart.width = 9, 17
        return chart

    def line(chart: ScatterChart, x: Reference, y: Reference, title: str, color: str,
             dash: str | None = None) -> None:
        series = Series(y, x, title=title)
        series.marker.symbol = "none"
        series.smooth = False
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.width = 22000
        if dash:
            series.graphicalProperties.line.dashStyle = dash
        chart.series.append(series)

    donut = DoughnutChart(holeSize=55)
    donut.title = "Paid vs remaining"
    donut.add_data(ref("W", 5, 8), titles_from_data=False)
    donut.set_categories(ref("V", 5, 8))
    donut.height, donut.width = 9, 11.5
    ws.add_chart(donut, "A22")

    yearly = BarChart()
    yearly.type, yearly.grouping, yearly.overlap = "col", "stacked", 100
    yearly.title = "Yearly principal vs interest"
    for col in "QRS":
        yearly.add_data(ref(col, 4, 4 + MAX_YEARS), titles_from_data=True)
    yearly.set_categories(ref("N", 5, 4 + MAX_YEARS))
    for series, color in zip(yearly.series, (BLUE, "EE5253", "10AC84"), strict=True):
        series.graphicalProperties.solidFill = color
    yearly.x_axis.title = "Year"
    yearly.x_axis.delete = yearly.y_axis.delete = False
    yearly.legend.position = "b"
    yearly.height, yearly.width = 9, 24
    ws.add_chart(yearly, "D22")

    balance = scatter("Outstanding balance", "Balance")
    line(balance, ref("A", START, LAST), ref("M", START, LAST), "With overpayments", "10AC84")
    line(balance, ref("AA", START, LAST), ref("AJ", START, LAST), "Without overpayments",
         "8395A7", dash="dash")
    line(balance, ref("V", 11, 12), ref("W", 11, 12), "Today", "576574", dash="sysDot")
    ws.add_chart(balance, "A40")

    split = scatter("EMI split per month", "Amount")
    line(split, ref("A", FIRST, LAST), ref("J", FIRST, LAST), "Principal", BLUE)
    line(split, ref("A", FIRST, LAST), ref("K", FIRST, LAST), "Interest", "EE5253")
    ws.add_chart(split, "F40")


# ================================================================ Other tabs
def build_overview_tab(ws) -> None:
    ws["A1"] = "📋 Loans overview"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("One row per loan tab. Type the tab's exact name in column A; the rest fills in. "
                "To add a loan: right-click a loan tab → Duplicate → rename it → add its name here.")
    ws["A2"].font = Font(italic=True, color="566573")

    columns = [  # (header, cell on the loan tab, number format, width)
        ("Tab name ✏️", None, None, 22),
        ("Loan name", "B5", None, 22),
        ("Currency", "B6", None, 10),
        ("Loan amount", "B7", MONEY, 16),
        ("Outstanding principal", "G18", MONEY, 18),
        ("Interest paid so far", "D16", MONEY, 18),
        ("Interest still to pay", "G16", MONEY, 18),
        ("Next EMI", "J16", MONEY, 16),
        ("Loan closes on", "J10", DATE_LONG, 16),
    ]
    for i, (header, _, _, width) in enumerate(columns, start=1):
        cell = ws.cell(4, i, header)
        is_input = i == 1
        cell.font = Font(bold=True, color="000000" if is_input else "FFFFFF")
        cell.fill = INPUT_FILL if is_input else HEADER_FILL
        cell.alignment = CENTER
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[4].height = 30

    for r in range(5, 5 + MAX_LOANS):
        ws.cell(r, 1).fill = INPUT_FILL
        for i, (_, source, fmt, _) in enumerate(columns[1:], start=2):
            cell = ws.cell(r, i, f'=IF($A{r}="","",IFERROR(INDIRECT("\'"&$A{r}&"\'!{source}"),'
                                 f'"⚠️ tab not found"))')
            if fmt:
                cell.number_format = fmt
    ws["A5"] = LOAN_TAB


def build_help_tab(ws) -> None:
    lines = [
        ("📘 How to use this sheet", TITLE_FONT),
        ("", None),
        ("Inputs", SECTION_FONT),
        ("• Yellow cells are inputs. Everything else is calculated - please don't type over it.", None),
        ("• Loan details are at the top-left of each loan tab: amount, rate, tenure, first EMI date, "
         "overpayment mode, threshold and a regular monthly extra payment.", None),
        ("• The schedule's length follows the tenure; rows after the loan is repaid stay blank.", None),
        ("", None),
        ("Changes during the loan (yellow columns in the monthly schedule)", SECTION_FONT),
        ("• Rate change (%): type the new rate in the month it starts. It applies from that month on.",
         None),
        ("• New remaining term (months): type how many months are left, counting from that month. "
         "Example: on a 20-year loan with 10 years left, type 60 in the next unpaid month to finish "
         "in 5 years instead. "
         "The EMI is recalculated to finish exactly then.", None),
        ("• Overpayment: type the extra amount paid in that month.", None),
        ("  - Reduce EMI mode: if it is above the threshold, the EMI is recalculated from the remaining "
         "principal over the remaining months; smaller overpayments still reduce the principal.", None),
        ("  - Reduce tenure mode: the EMI stays the same and the loan finishes earlier.", None),
        ("• Rate change in Reduce tenure mode keeps the current end date.", None),
        ("• To undo any change, clear the cell.", None),
        ("", None),
        ("Colours in the schedule", SECTION_FONT),
        ("• Orange = rate change   • Purple = term change   • Green = overpayment   "
         "• Grey = already paid", None),
        ("", None),
        ("Multiple loans", SECTION_FONT),
        ("• Right-click a loan tab → Duplicate → rename the copy (e.g. \"Flat\") → change its inputs.",
         None),
        ("• Add the new tab's name in column A of the \"Loans overview\" tab.", None),
        ("", None),
        ("Notes", SECTION_FONT),
        (f"• Up to {MAX_MONTHS} months ({MAX_YEARS} years) are supported per loan.", None),
        ("• 'Where you are today' uses today's date, so it updates by itself every month.", None),
        ("• Columns AA-AJ on each loan tab are helper columns used by the formulas and charts.", None),
    ]
    ws.column_dimensions["A"].width = 140
    for r, (text, font) in enumerate(lines, start=1):
        ws.cell(r, 1, text)
        if font:
            ws.cell(r, 1).font = font
        ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")


def build_workbook() -> Workbook:
    wb = Workbook()
    build_loan_tab(wb.active)
    build_overview_tab(wb.create_sheet("Loans overview"))
    build_help_tab(wb.create_sheet("How to use"))
    return wb


if __name__ == "__main__":
    build_workbook().save(OUTPUT)
    print(f"Wrote {OUTPUT}")
