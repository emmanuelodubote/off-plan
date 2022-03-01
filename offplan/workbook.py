"""Writes the Off Plan workbook. Every output is a live Excel formula; Python only supplies inputs and data."""

from __future__ import annotations

import datetime as dt

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break

from . import config as C
from .generate import Dataset

# ---------------------------------------------------------------- house style
INK, RUST, GREY, LINE_GREY, SAND, MUTED = "1A1A1A", "773A20", "808080", "D9D9D9", "EBE9E5", "595959"
GOOD, BAD = "3E6B5A", "773A20"
FONT = "Arial"

F_BASE = Font(name=FONT, size=10, color=INK)
F_BOLD = Font(name=FONT, size=10, color=INK, bold=True)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_NOTE = Font(name=FONT, size=9, color=MUTED, italic=True)
F_SMALL = Font(name=FONT, size=8, color=GREY)
F_TITLE = Font(name=FONT, size=16, color=INK, bold=True)
F_SUB = Font(name=FONT, size=10, color=MUTED)
F_SECTION = Font(name=FONT, size=10, color=RUST, bold=True)
F_HEAD = Font(name=FONT, size=9, color="FFFFFF", bold=True)
F_LINK = Font(name=FONT, size=10, color=RUST, underline="single")

FILL_HEAD = PatternFill("solid", fgColor=INK)
FILL_INPUT = PatternFill("solid", fgColor="FFF8E5")
FILL_SAND = PatternFill("solid", fgColor=SAND)
FILL_KPI = PatternFill("solid", fgColor="F5F4F1")

THIN = Side(style="thin", color=INK)
HAIR = Side(style="thin", color=LINE_GREY)
DOUBLE = Side(style="double", color=INK)
B_TOTAL = Border(top=THIN)
B_GRAND = Border(top=THIN, bottom=DOUBLE)
B_ROW = Border(bottom=HAIR)
B_RULE = Border(bottom=Side(style="medium", color=RUST))

USD = '#,##0;(#,##0);"-"'
K = '#,##0,;(#,##0,);"-"'  # shows dollars in $000
K1 = '#,##0.0,,;(#,##0.0,,);"-"'  # shows dollars in $m
PCT = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
DATE = "mm/dd/yyyy"
RIGHT = Alignment(horizontal="right")
CENTER = Alignment(horizontal="center")
WRAP = Alignment(wrap_text=True, vertical="top")

TAB_OUT, TAB_CALC, TAB_IN, TAB_DATA = INK, "808080", "0000FF", "B7B7B7"

LINES = [line for line, _ in C.LINES]
ROW = {}  # P&L layout shared by Budget, Actuals, Adjusted and Variance
_r = 8
for item in ["Installation revenue", "Service revenue", "Parts revenue", "Total revenue",
             "Materials", "Direct labor", "Subcontractors", "Fleet & fuel", "Total cost of sales",
             "Gross profit", "Gross margin %",
             "Salaries & benefits", "Rent & facilities", "Marketing", "Software & IT", "Insurance",
             "Professional fees", "Travel & meals", "Total operating expenses", "EBITDA", "EBITDA margin %"]:
    ROW[item] = _r
    _r += 1
SUBTOTALS = {
    "Total revenue": ("Installation revenue", "Parts revenue"),
    "Total cost of sales": ("Materials", "Fleet & fuel"),
    "Total operating expenses": ("Salaries & benefits", "Travel & meals"),
}
MONTH_COLS = [col(4 + i) for i in range(12)]  # D..O
FYC = "P"


def _title(ws, title, subtitle, tab):
    ws.sheet_properties.tabColor = tab
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2.5
    ws["B2"] = title
    ws["B2"].font = F_TITLE
    ws["B3"] = f"{C.COMPANY}  |  {subtitle}"
    ws["B3"].font = F_SUB
    ws["B4"] = "Synthetic data. Fictional company, illustrative only."
    ws["B4"].font = F_NOTE


def _head(ws, row, first_col, labels, widths=None, text_cols=(0,)):
    """Header row. Columns in text_cols are left-aligned (text); the rest are right-aligned (numbers)."""
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=first_col + i, value=text)
        c.font, c.fill = F_HEAD, FILL_HEAD
        c.alignment = Alignment(horizontal="left" if i in text_cols else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 26
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[col(first_col + i)].width = w


def _section(ws, cell, text):
    ws[cell] = text
    ws[cell].font = F_SECTION


def _name(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ---------------------------------------------------------------- data sheets
def _coa(wb):
    ws = wb.create_sheet("COA")
    _title(ws, "Chart of accounts", "Account to P&L line mapping", TAB_DATA)
    _head(ws, 6, 2, ["Account", "Account name", "P&L line", "Section"], [10, 30, 24, 20], text_cols=(1, 2, 3))
    for i, (acct, (name, line)) in enumerate(C.ACCOUNTS.items()):
        r = 7 + i
        for j, v in enumerate([acct, name, line, C.SECTION[line]]):
            c = ws.cell(row=r, column=2 + j, value=v)
            c.font, c.border = F_BASE, B_ROW
    last = 6 + len(C.ACCOUNTS)
    _name(wb, "COA_Account", f"COA!$B$7:$B${last}")
    _name(wb, "COA_Line", f"COA!$D$7:$D${last}")
    _name(wb, "COA_Section", f"COA!$E$7:$E${last}")
    _section(ws, "G5", "Review words")
    ws["G6"] = "Card purchases whose description contains one of these words are flagged when coded outside Materials."
    ws["G6"].font = F_NOTE
    for i, w in enumerate(REVIEW_WORDS):
        c = ws.cell(row=7 + i, column=7, value=w)
        c.font, c.fill = F_INPUT, FILL_INPUT
    _name(wb, "Review_Words", f"COA!$G$7:$G${6 + len(REVIEW_WORDS)}")


def _parties(wb):
    ws = wb.create_sheet("Counterparties")
    _title(ws, "Counterparty master", "Expected account for each supplier and billing source", TAB_DATA)
    _head(ws, 6, 2, ["Counterparty", "Expected account", "Note"], [28, 16, 60], text_cols=(0, 2))
    for i, (party, acct) in enumerate(C.PARTIES.items()):
        r = 7 + i
        note = "Posts to several accounts; excluded from the misposting test" if acct == "Multiple" else ""
        for j, v in enumerate([party, acct, note]):
            c = ws.cell(row=r, column=2 + j, value=v)
            c.font, c.border = (F_NOTE if j == 2 else F_BASE), B_ROW
        ws.cell(row=r, column=3).alignment = RIGHT
    last = 6 + len(C.PARTIES)
    _name(wb, "Party_Name", f"Counterparties!$B$7:$B${last}")
    _name(wb, "Party_Default", f"Counterparties!$C$7:$C${last}")


GL_COLS = [  # (header, width, named range or None)
    ("ID", 7, "GL_ID"), ("Posting date", 12, "GL_PostDate"), ("Period", 7, "GL_Month"),
    ("Service date", 12, "GL_SvcDate"),
    ("Entry type", 10, "GL_Type"), ("Counterparty", 24, "GL_Party"), ("Invoice no.", 13, None),
    ("Accrual ref", 13, "GL_Ref"), ("Account", 9, "GL_Account"), ("Description", 30, None),
    ("Amount", 13, "GL_Amount"),
    ("P&L line", 20, "GL_Line"), ("Invoice key", 12, "GL_InvKey"), ("Expected account", 10, None),
    ("Test: duplicate", 9, None), ("Test: unreversed accrual", 10, None), ("Test: misposted", 9, None),
    ("Test: cut-off", 9, None), ("Finding (original rules)", 18, "GL_Finding"),
    ("Adj 1 line", 20, "GL_Adj1Line"), ("Adj 1 period", 8, "GL_Adj1Month"), ("Adj 1 amount", 12, "GL_Adj1Amt"),
    ("Adj 2 line", 20, "GL_Adj2Line"), ("Adj 2 period", 8, "GL_Adj2Month"), ("Adj 2 amount", 12, "GL_Adj2Amt"),
    ("Proposed EBITDA effect", 12, "GL_Effect"),
    ("Review: invoice no. reused", 10, None), ("Review: same amount and service date", 11, None),
    ("Review: card line, other account", 10, None), ("Review flag", 22, "GL_Review"),
    ("Approved (Yes / No)", 10, "GL_Approved"),
    ("Draft adj line", 18, "GL_RAdj1Line"), ("Draft adj period", 8, "GL_RAdj1Month"),
    ("Draft adj amount", 12, "GL_RAdj1Amt"), ("Draft adj 2 line", 18, "GL_RAdj2Line"),
    ("Draft adj 2 amount", 12, "GL_RAdj2Amt"), ("Approved EBITDA effect", 12, "GL_ApprEffect"),
]
GL_FIRST = 7
GL_SPARE = 700  # blank rows that already carry the test formulas, so appended postings are tested
REVIEW_WORDS = ["copper", "fitting", "coil", "refrigerant", "compressor", "ductwork", "condenser"]


def _gl(wb, ds: Dataset):
    ws = wb.create_sheet("GL_Detail")
    _title(ws, "General ledger detail", f"P&L postings, FY{C.FY}, with audit tests and review flags", TAB_DATA)
    ws.sheet_view.showGridLines = True
    ws["M5"] = "Original audit tests and proposed adjustments (formulas)"
    ws["M5"].font = F_SECTION
    ws["AC5"] = "Review flags and approval: draft adjustments count only once approved"
    ws["AC5"].font = F_SECTION
    ws["B5"] = "Ledger extract (data). Append new postings below the last row; the formulas are already in place."
    ws["B5"].font = F_SECTION
    # Control totals from the source extract, typed in when the extract is loaded.
    ws["H2"], ws["H3"] = "Source extract: postings", "Source extract: total $"
    for c in ("H2", "H3"):
        ws[c].font, ws[c].alignment = F_BOLD, RIGHT
    ws["K2"], ws["K3"] = len(ds.gl), round(float(ds.gl.amount.sum()), 2)
    for c, fmt in (("K2", NUM), ("K3", '#,##0.00;(#,##0.00);"-"')):
        ws[c].font, ws[c].fill, ws[c].number_format = F_INPUT, FILL_INPUT, fmt
    _name(wb, "Src_Count", "GL_Detail!$K$2")
    _name(wb, "Src_Total", "GL_Detail!$K$3")
    _head(ws, 6, 2, [h for h, _, _ in GL_COLS], [w for _, w, _ in GL_COLS],
          text_cols=(3, 4, 5, 6, 8, 10, 18, 19, 22, 29, 31, 34))
    for j in range(len(GL_COLS)):
        ws.cell(row=6, column=2 + j).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[6].height = 40
    first, n = GL_FIRST, len(ds.gl)
    last = first + n - 1
    cap = last + GL_SPARE
    sect = lambda line: f'IF(INDEX(COA_Section,MATCH({line},COA_Line,0))="Revenue",1,-1)'  # noqa: E731
    rows = list(ds.gl.itertuples(index=False))
    for i in range(cap - first + 1):
        r = first + i
        e = rows[i] if i < n else None
        g = lambda expr: f'=IF($B{r}="","",{expr})'  # noqa: E731
        vals = ([e.id, e.post_date, None, e.svc_date, e.type, e.party, e.invoice or None,
                 e.ref or None, e.account, e.desc, e.amount] if e else [None] * 11)
        vals[2] = g(f"MONTH(C{r})")
        f = [
            g(f'IFERROR(INDEX(COA_Line,MATCH(J{r},COA_Account,0)),"Unmapped")'),
            g(f'IF(H{r}="","",IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(UPPER(H{r}),"INV-",""),"INV","")),UPPER(H{r})))'),
            g(f'IFERROR(INDEX(Party_Default,MATCH(G{r},Party_Name,0)),"Unknown")'),
            g(f'IF(H{r}="",0,IF(COUNTIFS(GL_Party,G{r},GL_InvKey,N{r},GL_Amount,L{r},GL_ID,"<"&B{r})>0,1,0))'),
            g(f'IF(AND(F{r}="Accrual",D{r}<12),IF(COUNTIFS(GL_Ref,I{r},GL_Type,"Reversal")=0,1,0),0)'),
            g(f'IF(OR(O{r}="Multiple",O{r}="Unknown"),0,IF(J{r}<>O{r},1,0))'),
            g(f'IF(AND(F{r}="Invoice",I{r}=""),IF(OR(YEAR(E{r})<>FY,MONTH(E{r})<>D{r}),1,0),0)'),
            g(f'IF(P{r}=1,"Duplicate",IF(Q{r}=1,"Unreversed accrual",IF(R{r}=1,"Misposted",IF(S{r}=1,"Cut-off",""))))'),
            g(f"M{r}"),
            g(f'IF(T{r}="Unreversed accrual",D{r}+1,D{r})'),
            g(f'IF(T{r}="",0,-L{r})'),
            g(f'IF(T{r}="Misposted",IFERROR(INDEX(COA_Line,MATCH(O{r},COA_Account,0)),M{r}),M{r})'),
            g(f'IF(T{r}="Cut-off",IF(YEAR(E{r})<>FY,0,MONTH(E{r})),D{r})'),
            g(f'IF(OR(T{r}="Misposted",T{r}="Cut-off"),L{r},0)'),
            g(f'IF(T{r}="",0,IF(AND(V{r}>=1,V{r}<=12),W{r},0)*{sect(f"U{r}")}'
              f'+IF(AND(Y{r}>=1,Y{r}<=12),Z{r},0)*{sect(f"X{r}")})'),
            # Review flags: route for review, never adjust on their own.
            g(f'IF(H{r}="",0,IF(COUNTIFS(GL_Party,G{r},GL_InvKey,N{r},GL_Amount,"<>"&L{r})>0,1,0))'),
            g(f'IF(OR(F{r}<>"Invoice",T{r}<>""),0,IF(COUNTIFS(GL_Party,G{r},GL_Amount,L{r},GL_SvcDate,E{r},'
              f'GL_Type,"Invoice",GL_InvKey,"<>"&N{r})=0,0,IF(COUNTIFS(GL_Party,G{r},GL_Amount,L{r},'
              f'GL_SvcDate,E{r},GL_Type,"Invoice",GL_InvKey,"<>"&N{r},GL_ID,"<"&B{r})>0,2,1)))'),
            g(f'IF(AND(O{r}="Multiple",M{r}<>"Materials",T{r}=""),'
              f'IF(SUMPRODUCT(--ISNUMBER(SEARCH(Review_Words,K{r})))>0,1,0),0)'),
            g(f'IF(AC{r}=2,"Possible duplicate",IF(AC{r}=1,"Possible duplicate (first entry)",'
              f'IF(AB{r}=1,"Invoice no. reused",IF(AD{r}=1,"Card line: check account",""))))'),
            None,  # Approved: input
            g(f'IF(AE{r}="Possible duplicate",M{r},IF(AE{r}="Card line: check account",M{r},""))'),
            g(f"D{r}"),
            g(f'IF(OR(AE{r}="Possible duplicate",AE{r}="Card line: check account"),-L{r},0)'),
            g(f'IF(AE{r}="Card line: check account","Materials","")'),
            g(f'IF(AE{r}="Card line: check account",L{r},0)'),
            g(f'IF(AF{r}<>"Yes",0,IF(T{r}<>"",AA{r},0)+IF(AG{r}="",0,AI{r}*{sect(f"AG{r}")})'
              f'+IF(AJ{r}="",0,AK{r}*{sect(f"AJ{r}")}))'),
        ]
        for j, v in enumerate(vals + f):
            c = ws.cell(row=r, column=2 + j, value=v)
            c.font = F_BASE
        af = ws.cell(row=r, column=32)
        af.fill, af.font, af.alignment = FILL_INPUT, F_INPUT, CENTER
        ws.cell(row=r, column=3).number_format = DATE
        ws.cell(row=r, column=5).number_format = DATE
        for cc in (12, 23, 26, 27, 35, 37, 38):
            ws.cell(row=r, column=cc).number_format = '#,##0.00;(#,##0.00);"-"'
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"AF{first}:AF{cap}")
    # Named ranges grow with the ledger: they cover the populated rows, counted from column B.
    _name(wb, "GL_N", f"COUNTA(GL_Detail!$B${first}:$B${cap})")
    for j, (_, _, name) in enumerate(GL_COLS):
        if name:
            letter = col(2 + j)
            _name(wb, name, f"OFFSET(GL_Detail!${letter}${first},0,0,GL_N,1)")
    ws.freeze_panes = "D7"
    end_col = col(1 + len(GL_COLS))
    ws.auto_filter.ref = f"B6:{end_col}{last}"
    ws.conditional_formatting.add(
        f"B{first}:{end_col}{cap}",
        FormulaRule(formula=[f'$T{first}<>""'], fill=PatternFill("solid", fgColor="F6E7E1")))
    ws.conditional_formatting.add(
        f"B{first}:{end_col}{cap}",
        FormulaRule(formula=[f'$AE{first}<>""'], fill=PatternFill("solid", fgColor="FBF1D9")))
    return first, last, cap


def _drivers(wb):
    ws = wb.create_sheet("Drivers")
    _title(ws, "Budget drivers", f"FY{C.FY} budget assumptions, approved before the year began", TAB_IN)
    ws.column_dimensions["B"].width = 44
    ws.column_dimensions["C"].width = 14
    _section(ws, "B5", "General")
    gen = [("Fiscal year", C.FY, "0", "FY"),
           ("Materiality threshold, $", C.MATERIALITY_USD, USD, "MatUSD"),
           ("Materiality threshold, % of budget", C.MATERIALITY_PCT, PCT, "MatPct"),
           ("Material when the variance passes (Both / Either) threshold", "Both", "@", "MatRule")]
    for i, (label, v, fmt, name) in enumerate(gen):
        r = 6 + i
        ws.cell(row=r, column=2, value=label).font = F_BASE
        c = ws.cell(row=r, column=4, value=v)
        c.font, c.fill, c.number_format = F_INPUT, FILL_INPUT, fmt
        _name(wb, name, f"Drivers!$D${r}")
    dvr = DataValidation(type="list", formula1='"Both,Either"', allow_blank=False)
    ws.add_data_validation(dvr)
    dvr.add("D9")
    ws["E9"] = "Policy choice. Both: dollar and percent thresholds must be met. Either: one is enough."
    ws["E9"].font = F_NOTE
    _section(ws, "B10", "Monthly drivers")
    _head(ws, 11, 2, ["Driver", "Unit"] + C.MONTH_LABELS + [f"FY{C.FY}"])
    for i in range(14):
        ws.column_dimensions[col(4 + i)].width = 10
    ws.column_dimensions["C"].width = 14
    mrow = {}
    for i, (name, vals) in enumerate(C.BUDGET_MONTHLY.items()):
        r = 12 + i
        mrow[name] = r
        ws.cell(row=r, column=2, value=name).font = F_BASE
        ws.cell(row=r, column=3, value=C.MONTHLY_UNITS[name]).font = F_SMALL
        for j, v in enumerate(vals):
            c = ws.cell(row=r, column=4 + j, value=v)
            c.font, c.fill, c.number_format = F_INPUT, FILL_INPUT, NUM
        avg = name in ("Trucks in service", "Office headcount")
        c = ws.cell(row=r, column=16, value=f"={'AVERAGE' if avg else 'SUM'}(D{r}:O{r})")
        c.font, c.number_format = F_BOLD, (NUM1 if avg else NUM)
    _section(ws, "B19", "Rates and assumptions")
    _head(ws, 20, 2, ["Assumption", "Unit", "Value"])
    rate = {}
    for i, (name, (v, unit)) in enumerate(C.BUDGET_RATES.items()):
        r = 21 + i
        rate[name] = f"Drivers!$D${r}"
        ws.cell(row=r, column=2, value=name).font = F_BASE
        ws.cell(row=r, column=3, value=unit).font = F_SMALL
        c = ws.cell(row=r, column=4, value=v)
        c.font, c.fill = F_INPUT, FILL_INPUT
        c.number_format = PCT if unit == "%" else ('#,##0.0' if isinstance(v, float) else NUM)
    ws.freeze_panes = "D12"
    return mrow, rate


def _ops(wb, ds: Dataset):
    ws = wb.create_sheet("Ops_Actuals")
    _title(ws, "Operating actuals", "Volumes from the field service system, used for the variance bridge", TAB_DATA)
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 12
    _head(ws, 6, 2, ["Metric", "Unit"] + C.MONTH_LABELS + [f"FY{C.FY}"])
    for i in range(13):
        ws.column_dimensions[col(4 + i)].width = 10
    units = {"Installation projects completed": "projects", "Service calls": "calls", "Field hours": "hours",
             "Field labor rate": "$ per hour", "Trucks in service": "trucks", "Office headcount": "people"}
    orow = {}
    for i, metric in enumerate(ds.ops.index):
        r = 7 + i
        orow[metric] = r
        ws.cell(row=r, column=2, value=metric).font = F_BASE
        ws.cell(row=r, column=3, value=units[metric]).font = F_SMALL
        for j, m in enumerate(C.MONTHS):
            c = ws.cell(row=r, column=4 + j, value=float(ds.ops.loc[metric, m]))
            c.font, c.number_format = F_BASE, (NUM1 if metric == "Field labor rate" else NUM)
        if metric == "Field labor rate":
            h = orow["Field hours"]
            fy = f"=SUMPRODUCT(D{h}:O{h},D{r}:O{r})/P{h}"
        elif metric in ("Trucks in service", "Office headcount"):
            fy = f"=AVERAGE(D{r}:O{r})"
        else:
            fy = f"=SUM(D{r}:O{r})"
        c = ws.cell(row=r, column=16, value=fy)
        c.font, c.number_format = F_BOLD, (NUM if metric in ("Field hours", "Service calls",
                                                             "Installation projects completed") else NUM1)
    ws.freeze_panes = "D7"
    return orow


# ---------------------------------------------------------------- P&L grids
def _grid(wb, name, title, subtitle, cell_formula, tab=TAB_CALC, memo=None):
    ws = wb.create_sheet(name)
    _title(ws, title, subtitle, tab)
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 3
    for i in range(13):
        ws.column_dimensions[col(4 + i)].width = 12
    for j, m in enumerate(C.MONTHS):
        c = ws.cell(row=6, column=4 + j, value=m)
        c.font, c.alignment = F_SMALL, RIGHT
    ws.cell(row=6, column=2, value="Period number").font = F_SMALL
    _head(ws, 7, 2, ["$", ""] + C.MONTH_LABELS + [f"FY{C.FY}"])
    for item, r in ROW.items():
        label = ws.cell(row=r, column=2, value=item)
        is_pct = item.endswith("%")
        for j, L in enumerate(MONTH_COLS + [FYC]):
            if item in SUBTOTALS:
                a, b = SUBTOTALS[item]
                v = f"=SUM({L}{ROW[a]}:{L}{ROW[b]})"
            elif item == "Gross profit":
                v = f"={L}{ROW['Total revenue']}-{L}{ROW['Total cost of sales']}"
            elif item == "EBITDA":
                v = f"={L}{ROW['Gross profit']}-{L}{ROW['Total operating expenses']}"
            elif item == "Gross margin %":
                v = f"=IFERROR({L}{ROW['Gross profit']}/{L}{ROW['Total revenue']},0)"
            elif item == "EBITDA margin %":
                v = f"=IFERROR({L}{ROW['EBITDA']}/{L}{ROW['Total revenue']},0)"
            elif L == FYC:
                v = f"=SUM(D{r}:O{r})"
            else:
                v = cell_formula(item, L, r)
            c = ws.cell(row=r, column=4 + j, value=v)
            c.number_format = PCT if is_pct else USD
            c.font = F_NOTE if is_pct else F_BASE
        if item in SUBTOTALS or item in ("Gross profit", "EBITDA"):
            label.font = F_BOLD
            for j in range(13):
                ws.cell(row=r, column=4 + j).font = F_BOLD
                ws.cell(row=r, column=4 + j).border = B_GRAND if item == "EBITDA" else B_TOTAL
            label.border = B_GRAND if item == "EBITDA" else B_TOTAL
        elif is_pct:
            label.font = F_NOTE
        else:
            label.font = F_BASE
            label.alignment = Alignment(indent=1)
    if memo:
        _section(ws, f"B{ROW['EBITDA margin %'] + 2}", "Memo")
        for i, (label, f) in enumerate(memo):
            r = ROW["EBITDA margin %"] + 3 + i
            ws.cell(row=r, column=2, value=label).font = F_BASE
            for j, L in enumerate(MONTH_COLS):
                c = ws.cell(row=r, column=4 + j, value=f(L))
                c.font, c.number_format = F_BASE, NUM
            c = ws.cell(row=r, column=16, value=f"=SUM(D{r}:O{r})")
            c.font, c.number_format = F_BOLD, NUM
    ws.freeze_panes = "D8"
    return ws


def _budget(wb, mrow, rate):
    def f(item, L, r):
        d = lambda name: f"Drivers!{L}${mrow[name]}"  # noqa: E731
        inst = f"{L}{ROW['Installation revenue']}"
        parts = f"{L}{ROW['Parts revenue']}"
        return {
            "Installation revenue": f"={d('Installation projects completed')}*{rate['Average installation project value']}",
            "Service revenue": f"={d('Service calls')}*{rate['Average service ticket']}",
            "Parts revenue": f"={d('Service calls')}*{rate['Parts sold per service call']}",
            "Materials": f"={inst}*{rate['Materials cost, % of installation revenue']}+{parts}*{rate['Parts cost, % of parts revenue']}",
            "Direct labor": f"=({d('Installation projects completed')}*{rate['Field hours per installation project']}"
                            f"+{d('Service calls')}*{rate['Field hours per service call']})*{rate['Field labor rate, fully loaded']}",
            "Subcontractors": f"={inst}*{rate['Subcontractors, % of installation revenue']}",
            "Fleet & fuel": f"={d('Trucks in service')}*{rate['Fleet cost per truck per month']}",
            "Salaries & benefits": f"={d('Office headcount')}*{rate['Office cost per head per month']}",
            "Rent & facilities": f"={rate['Rent & facilities per month']}",
            "Marketing": f"={d('Marketing spend')}",
            "Software & IT": f"={rate['Software & IT per month']}",
            "Insurance": f"={rate['Insurance per month']}",
            "Professional fees": f"={d('Professional fees')}",
            "Travel & meals": f"={rate['Travel & meals per month']}",
        }[item]

    memo = [("Field hours", lambda L: f"=Drivers!{L}${mrow['Installation projects completed']}*"
                                      f"{rate['Field hours per installation project']}+Drivers!{L}${mrow['Service calls']}*"
                                      f"{rate['Field hours per service call']}")]
    _grid(wb, "Budget", "Budget P&L", f"FY{C.FY} approved budget, built from the drivers", f, memo=memo)
    return ROW["EBITDA margin %"] + 3  # memo row: field hours


def _actuals(wb):
    def f(item, L, r):
        return f"=SUMIFS(GL_Amount,GL_Line,$B{r},GL_Month,{L}$6)"
    _grid(wb, "Actuals", "Reported actuals P&L", "As posted in the general ledger, before review", f)


def _adjusted(wb):
    def f(item, L, r):
        return (f"=Actuals!{L}{r}+SUMIFS(GL_Adj1Amt,GL_Adj1Line,$B{r},GL_Adj1Month,{L}$6)"
                f"+SUMIFS(GL_Adj2Amt,GL_Adj2Line,$B{r},GL_Adj2Month,{L}$6)")
    _grid(wb, "Adjusted", "P&L after proposed adjustments",
          "Reported actuals plus every adjustment proposed by the original rules, approved or not", f)


def _approved(wb):
    def f(item, L, r):
        ok = 'GL_Approved,"Yes"'
        return (f"=Actuals!{L}{r}+SUMIFS(GL_Adj1Amt,GL_Adj1Line,$B{r},GL_Adj1Month,{L}$6,{ok})"
                f"+SUMIFS(GL_Adj2Amt,GL_Adj2Line,$B{r},GL_Adj2Month,{L}$6,{ok})"
                f"+SUMIFS(GL_RAdj1Amt,GL_RAdj1Line,$B{r},GL_RAdj1Month,{L}$6,{ok})"
                f"+SUMIFS(GL_RAdj2Amt,GL_RAdj2Line,$B{r},GL_RAdj1Month,{L}$6,{ok})")
    _grid(wb, "Approved", "P&L after approved adjustments",
          "Reported actuals plus only the adjustments marked Yes in GL_Detail column AF", f)


# ---------------------------------------------------------------- outputs
VAR_HEAD = ["$000", "Budget", "Reported actual", "Variance", "Var %", "F / (U)", "After proposed adj.",
            "Variance after adj.", "Var %", "Proposed adj.", "Material", "Review note"]


def _variance(wb):
    ws = wb.create_sheet("Variance")
    _title(ws, "Variance analysis", "Budget vs actual by P&L line, reported and after proposed adjustments", TAB_OUT)
    ws["B5"] = "Variances are shown as profit impact: positive is favourable (F), negative is unfavourable (U)."
    ws["B5"].font = F_NOTE
    # Selectors
    ws["L2"], ws["L3"] = "View", "Through month"
    ws["M2"], ws["M3"] = "Year to date", "Dec"
    for c in ("L2", "L3"):
        ws[c].font, ws[c].alignment = F_BOLD, RIGHT
    for c in ("M2", "M3"):
        ws[c].font, ws[c].fill, ws[c].alignment = F_INPUT, FILL_INPUT, CENTER
    dv1 = DataValidation(type="list", formula1='"Year to date,Single month"', allow_blank=False)
    dv2 = DataValidation(type="list", formula1='"' + ",".join(C.MONTH_LABELS) + '"', allow_blank=False)
    ws.add_data_validation(dv1)
    ws.add_data_validation(dv2)
    dv1.add("M2")
    dv2.add("M3")
    ws["O2"], ws["O3"] = "From period", "To period"
    ws["P3"] = "=MATCH(M3,Budget!$D$7:$O$7,0)"
    ws["P2"] = '=IF(M2="Year to date",1,P3)'
    for c in ("O2", "O3"):
        ws[c].font, ws[c].alignment = F_SMALL, RIGHT
    for c in ("P2", "P3"):
        ws[c].font = F_SMALL
    _head(ws, 7, 2, VAR_HEAD, [30, 11, 11, 11, 8, 7, 11, 11, 8, 11, 9, 36], text_cols=(0, 11))
    for cc in (7, 12):
        ws.cell(row=7, column=cc).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def period(sheet, r):
        return f"SUMPRODUCT((Budget!$D$6:$O$6>=$P$2)*(Budget!$D$6:$O$6<=$P$3)*{sheet}!$D${r}:$O${r})"

    for item, r in ROW.items():
        label = ws.cell(row=r, column=2, value=item)
        is_pct = item.endswith("%")
        is_tot = item in SUBTOTALS or item in ("Gross profit", "EBITDA")
        if is_pct:
            base = "Gross profit" if item.startswith("Gross") else "EBITDA"
            rb = ROW[base]
            vals = {3: f"=IFERROR(C{rb}/C{ROW['Total revenue']},0)", 4: f"=IFERROR(D{rb}/D{ROW['Total revenue']},0)",
                    8: f"=IFERROR(H{rb}/H{ROW['Total revenue']},0)"}
            for cc, v in vals.items():
                c = ws.cell(row=r, column=cc, value=v)
                c.number_format, c.font = PCT, F_NOTE
            label.font = F_NOTE
            continue
        # Revenue and profit lines: higher is better. Cost lines: lower is better.
        sign = "1" if (item in LINES and C.SECTION[item] == "Revenue") or item in (
            "Total revenue", "Gross profit", "EBITDA") else "-1"
        f = {
            3: f"={period('Budget', r)}",
            4: f"={period('Actuals', r)}",
            5: f"=(D{r}-C{r})*{sign}",
            6: f"=IFERROR(E{r}/ABS(C{r}),0)",
            7: f'=IF(ROUND(E{r},0)=0,"",IF(E{r}>0,"F","U"))',
            8: f"={period('Adjusted', r)}",
            9: f"=(H{r}-C{r})*{sign}",
            10: f"=IFERROR(I{r}/ABS(C{r}),0)",
            11: f"=E{r}-I{r}",
            12: (f'=IF(AND(ROUND(C{r},0)=0,ABS(H{r})>=MatUSD),"Unbudgeted",'
                 f'IF(IF(MatRule="Either",OR(ABS(I{r})>=MatUSD,ABS(J{r})>=MatPct),'
                 f'AND(ABS(I{r})>=MatUSD,ABS(J{r})>=MatPct)),"Yes",""))'),
            13: (f'=IF(L{r}="Unbudgeted","Unbudgeted spend: explain",'
                 f'IF(AND(L{r}="Yes",ABS(K{r})>=MatUSD),"Variance to explain; proposed adjustments also apply",'
                 f'IF(L{r}="Yes","Variance to explain",'
                 f'IF(AND(ABS(E{r})>=MatUSD,ABS(F{r})>=MatPct,ROUND(I{r},0)=0),"Reported variance is proposed adjustments only",'
                 f'IF(ROUND(I{r},0)<>0,"Below threshold","")))))'),
        }
        for cc, v in f.items():
            c = ws.cell(row=r, column=cc, value=v)
            c.font = F_BOLD if is_tot else F_BASE
            c.number_format = {6: PCT, 10: PCT, 7: "@", 12: "@", 13: "@"}.get(cc, K)
            if cc in (7, 12):
                c.alignment = CENTER
            if is_tot:
                c.border = B_GRAND if item == "EBITDA" else B_TOTAL
        ws.cell(row=r, column=13).font = F_NOTE
        label.font = F_BOLD if is_tot else F_BASE
        if is_tot:
            label.border = B_GRAND if item == "EBITDA" else B_TOTAL
        else:
            label.alignment = Alignment(indent=1)
    end = ROW["EBITDA margin %"]
    ws.conditional_formatting.add(f"G8:G{end}", CellIsRule(operator="equal", formula=['"U"'], font=Font(name=FONT, color=BAD, bold=True)))
    ws.conditional_formatting.add(f"G8:G{end}", CellIsRule(operator="equal", formula=['"F"'], font=Font(name=FONT, color=GOOD, bold=True)))
    ws.conditional_formatting.add(f"L8:L{end}", CellIsRule(operator="equal", formula=['"Yes"'], font=Font(name=FONT, color=RUST, bold=True)))
    n = end + 2
    notes = [
        "Reported actual: the P&L as posted. After proposed adj.: after the adjustments proposed on GL_Detail, approved or not.",
        "Variance after adj.: budget vs actual after proposed adjustments, the variance management should explain.",
        "Proposed adj.: reported variance less variance after adjustments, the part proposed as bookkeeping. Not final until approved.",
        "Material: variance after adjustments at or above the thresholds on the Drivers sheet (both, or either, per the rule there).",
        "Unbudgeted: a line with no budget and spend at or above the dollar threshold. Below threshold: a variance remains but is under the thresholds.",
    ]
    for i, t in enumerate(notes):
        ws.cell(row=n + i, column=2, value=t).font = F_NOTE
    ws.freeze_panes = "C8"


AFTER = "EBITDA after proposed adjustments"
PROPOSED = "Proposed bookkeeping adjustments"
BRIDGE = [
    "Budget EBITDA", "Installation volume (revenue impact)", "Installation price and mix",
    "Service call volume (revenue impact)", "Service ticket value", "Parts sales", "Materials: revenue driven",
    "Materials: cost rate", "Direct labor: volume", "Direct labor: efficiency", "Direct labor: pay rate",
    "Subcontractors", "Fleet & fuel", "Operating expenses", AFTER, PROPOSED, "Reported EBITDA",
]
BRIDGE_TOTALS = {"Budget EBITDA", AFTER, "Reported EBITDA"}
CONTRIB = [
    "Budget EBITDA", "Volume: installation projects at budget contribution",
    "Volume: service calls at budget contribution", "Revenue price and mix", "Materials price and usage",
    "Direct labor: efficiency", "Direct labor: pay rate", "Subcontractors", "Fleet & fuel", "Operating expenses",
    AFTER,
]


def _bridge(wb, mrow, rate, orow, hours_row):
    ws = wb.create_sheet("Bridge")
    _title(ws, "EBITDA bridge", f"FY{C.FY} budget to reported EBITDA, $000. Revenue-impact lines are revenue, "
           "not profit; the contribution view below flexes costs with units.", TAB_OUT)
    _head(ws, 6, 2, ["$000", "Amount", "Calculation"], [34, 12, 62], text_cols=(0, 2))
    P = FYC
    bud = lambda item: f"Budget!${P}${ROW[item]}"  # noqa: E731
    adj = lambda item: f"Adjusted!${P}${ROW[item]}"  # noqa: E731
    rep = lambda item: f"Actuals!${P}${ROW[item]}"  # noqa: E731
    bp, ap = f"Drivers!$P${mrow['Installation projects completed']}", f"Ops_Actuals!$P${orow['Installation projects completed']}"
    bc, ac = f"Drivers!$P${mrow['Service calls']}", f"Ops_Actuals!$P${orow['Service calls']}"
    bh, ah = f"Budget!$P${hours_row}", f"Ops_Actuals!$P${orow['Field hours']}"
    hp, hc = rate['Field hours per installation project'], rate['Field hours per service call']
    lr = rate['Field labor rate, fully loaded']
    std = f"({ap}*{hp}+{ac}*{hc})"  # standard hours for the work actually done
    r0 = 7
    rows = {name: r0 + i for i, name in enumerate(BRIDGE)}
    exp_mat = (f"({adj('Installation revenue')}*{rate['Materials cost, % of installation revenue']}"
               f"+{adj('Parts revenue')}*{rate['Parts cost, % of parts revenue']})")
    formulas = {
        "Budget EBITDA": (f"={bud('EBITDA')}", "Budget P&L"),
        "Installation volume (revenue impact)": (f"=({ap}-{bp})*{rate['Average installation project value']}",
                                "Revenue: (actual projects - budget projects) x budget project value"),
        "Installation price and mix": (f"={adj('Installation revenue')}-{bud('Installation revenue')}-C{r0 + 1}",
                                       "Installation revenue variance not explained by volume"),
        "Service call volume (revenue impact)": (f"=({ac}-{bc})*{rate['Average service ticket']}",
                                "Revenue: (actual calls - budget calls) x budget ticket"),
        "Service ticket value": (f"={adj('Service revenue')}-{bud('Service revenue')}-C{r0 + 3}",
                                 "Service revenue variance not explained by call volume"),
        "Parts sales": (f"={adj('Parts revenue')}-{bud('Parts revenue')}", "Parts revenue variance"),
        "Materials: revenue driven": (f"=-({exp_mat}-{bud('Materials')})",
                              "Budget cost rates applied to actual revenue (price included), less budget materials"),
        "Materials: cost rate": (f"=-({adj('Materials')}-{exp_mat})",
                                 "Actual materials less budget cost rates applied to actual revenue"),
        "Direct labor: volume": (f"=-({std}-{bh})*{lr}",
                                 "(Standard hours for actual work - budget hours) x budget rate"),
        "Direct labor: efficiency": (f"=-({ah}-{std})*{lr}",
                                     "(Actual hours - standard hours for actual work) x budget rate"),
        "Direct labor: pay rate": (f"=-({adj('Direct labor')}-{ah}*{lr})",
                                   "Actual labor cost less actual hours at budget rate"),
        "Subcontractors": (f"=-({adj('Subcontractors')}-{bud('Subcontractors')})", "Subcontractor cost variance"),
        "Fleet & fuel": (f"=-({adj('Fleet & fuel')}-{bud('Fleet & fuel')})", "Fleet cost variance"),
        "Operating expenses": (f"=-({adj('Total operating expenses')}-{bud('Total operating expenses')})",
                               "Total operating expense variance"),
        AFTER: (f"=SUM(C{r0}:C{rows['Operating expenses']})", "P&L after proposed adjustments"),
        PROPOSED: (f"={rep('EBITDA')}-{adj('EBITDA')}",
                   "Reported EBITDA less EBITDA after proposed adjustments. Not final until approved."),
        "Reported EBITDA": (f"=C{rows[AFTER]}+C{rows[PROPOSED]}", "Reported actuals P&L"),
    }
    totals = BRIDGE_TOTALS
    for name, r in rows.items():
        f, how = formulas[name]
        lab = ws.cell(row=r, column=2, value=name)
        c = ws.cell(row=r, column=3, value=f)
        c.number_format = K
        ws.cell(row=r, column=4, value=how).font = F_NOTE
        if name in totals:
            lab.font = c.font = F_BOLD
            lab.border = c.border = B_TOTAL if name != "Reported EBITDA" else B_GRAND
        else:
            lab.font, c.font = F_BASE, F_BASE
            lab.alignment = Alignment(indent=1)
    # Waterfall helper (stacked columns with an invisible base)
    # Chart data sits to the right of the print area, one row per bridge step.
    hr = 6
    _section(ws, "G5", "Chart data, $000")
    _head(ws, hr, 7, ["Step", "Base", "Increase", "Decrease", "Total"], [26, 9, 9, 9, 9])
    ws.column_dimensions["F"].width = 4
    for i, name in enumerate(BRIDGE):
        r = hr + 1 + i
        src = f"$C${rows[name]}"
        ws.cell(row=r, column=7, value=name).font = F_SMALL
        if name in totals:
            vals = ["=0", "=0", "=0", f"={src}/1000"]
        else:
            prev_cum = (f"SUM($C${r0}:$C${rows[name] - 1})"
                        f"-SUMPRODUCT(($B${r0}:$B${rows[name] - 1}=\"{AFTER}\")*$C${r0}:$C${rows[name] - 1})")
            cum_before = f"({prev_cum})"
            vals = [f"=MIN({cum_before},{cum_before}+{src})/1000", f"=MAX({src},0)/1000", f"=MAX(-{src},0)/1000", "=0"]
        for j, v in enumerate(vals):
            c = ws.cell(row=r, column=8 + j, value=v)
            c.font, c.number_format = F_SMALL, '#,##0;(#,##0);"-"'
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = f"FY{C.FY} EBITDA bridge, budget to reported ($000)"
    data = Reference(ws, min_col=8, max_col=11, min_row=hr, max_row=hr + len(BRIDGE))
    cats = Reference(ws, min_col=7, min_row=hr + 1, max_row=hr + len(BRIDGE))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    colors = [None, GOOD, BAD, INK]
    for s, color in zip(ch.series, colors):
        if color is None:
            s.graphicalProperties = GraphicalProperties(noFill=True)
            s.graphicalProperties.line = LineProperties(noFill=True)
        else:
            s.graphicalProperties = GraphicalProperties(solidFill=color)
            s.graphicalProperties.line = LineProperties(solidFill=color)
    ch.gapWidth = 40
    ch.legend = None
    ch.y_axis.numFmt = "#,##0"
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=LINE_GREY))
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.height, ch.width = 10, 23
    chart_row = rows["Reported EBITDA"] + 3
    ws.add_chart(ch, f"B{chart_row}")
    ws.row_breaks.append(Break(id=chart_row - 1))

    # Contribution view: flex the budget to actual units, so volume is a profit effect.
    cv0 = chart_row + 24
    ws.row_breaks.append(Break(id=cv0 - 1))
    _section(ws, f"B{cv0}", "Contribution view: budget flexed to actual units, $000")
    _head(ws, cv0 + 1, 2, ["$000", "Amount", "Calculation"], text_cols=(0, 2))
    pv, tk, pp = (rate['Average installation project value'], rate['Average service ticket'],
                  rate['Parts sold per service call'])
    mi, mp, sc = (rate['Materials cost, % of installation revenue'], rate['Parts cost, % of parts revenue'],
                  rate['Subcontractors, % of installation revenue'])
    flex_rev = f"({ap}*{pv}+{ac}*({tk}+{pp}))"
    flex_mat = f"({ap}*{pv}*{mi}+{ac}*{pp}*{mp})"
    flex_sub = f"({ap}*{pv}*{sc})"
    cpr = f"({pv}*(1-{mi}-{sc})-{hp}*{lr})"
    ccl = f"({tk}+{pp}*(1-{mp})-{hc}*{lr})"
    crow = {name: cv0 + 2 + i for i, name in enumerate(CONTRIB)}
    cform = {
        "Budget EBITDA": (f"={bud('EBITDA')}", "Budget P&L"),
        "Volume: installation projects at budget contribution": (
            f"=({ap}-{bp})*{cpr}", "(Actual - budget projects) x budget contribution per project"),
        "Volume: service calls at budget contribution": (
            f"=({ac}-{bc})*{ccl}", "(Actual - budget calls) x budget contribution per call"),
        "Revenue price and mix": (f"={adj('Total revenue')}-{flex_rev}", "Actual revenue less revenue at budget prices"),
        "Materials price and usage": (f"=-({adj('Materials')}-{flex_mat})",
                                      "Actual materials less budget cost rates on actual units"),
        "Direct labor: efficiency": (f"=-({ah}-{std})*{lr}", "Same as the bridge above"),
        "Direct labor: pay rate": (f"=-({adj('Direct labor')}-{ah}*{lr})", "Same as the bridge above"),
        "Subcontractors": (f"=-({adj('Subcontractors')}-{flex_sub})", "Actual less budget rate on actual units"),
        "Fleet & fuel": (f"=-({adj('Fleet & fuel')}-{bud('Fleet & fuel')})", "Fixed: not flexed"),
        "Operating expenses": (f"=-({adj('Total operating expenses')}-{bud('Total operating expenses')})",
                               "Fixed: not flexed"),
        AFTER: (f"=SUM(C{crow['Budget EBITDA']}:C{crow['Operating expenses']})", "Ties to the bridge above"),
    }
    for name, r in crow.items():
        f, how = cform[name]
        lab = ws.cell(row=r, column=2, value=name)
        c = ws.cell(row=r, column=3, value=f)
        c.number_format = K
        ws.cell(row=r, column=4, value=how).font = F_NOTE
        if name in ("Budget EBITDA", AFTER):
            lab.font = c.font = F_BOLD
            lab.border = c.border = B_TOTAL
        else:
            lab.font, c.font = F_BASE, F_BASE
            lab.alignment = Alignment(indent=1)
    ws.print_area = f"A1:E{crow[AFTER] + 1}"

    # Ranking helper for the Summary commentary: the step amounts, totals blanked out.
    _section(ws, "M5", "Contribution view steps, for the Summary commentary")
    _head(ws, hr, 13, ["Step", "Amount"], [44, 11])
    steps = [n for n in CONTRIB if n not in ("Budget EBITDA", AFTER)]
    for i, name in enumerate(steps):
        r = hr + 1 + i
        ws.cell(row=r, column=13, value=name).font = F_SMALL
        c = ws.cell(row=r, column=14, value=f"=$C${crow[name]}")
        c.font, c.number_format = F_SMALL, K
    _name(wb, "Step_Name", f"Bridge!$M${hr + 1}:$M${hr + len(steps)}")
    _name(wb, "Step_Amt", f"Bridge!$N${hr + 1}:$N${hr + len(steps)}")
    ws.freeze_panes = "B7"
    return rows, crow


SUMMARY_TABLE_TOP = 16
SUMMARY_ITEMS = [item for item in ROW if not item.endswith("%")]


def _checks(wb, mrow, rate, bridge_rows, contrib_rows, gl_first, gl_cap):
    ws = wb.create_sheet("Checks")
    _title(ws, "Model checks", "Integrity tests; every check must show OK before results are used", TAB_OUT)
    _head(ws, 6, 2, ["Check", "Value", "Expected", "Difference", "Status"], [66, 14, 14, 12, 10])
    grid_sum = lambda s: f"SUM({s}!$P${ROW['Total revenue']},{s}!$P${ROW['Total cost of sales']},{s}!$P${ROW['Total operating expenses']})"  # noqa: E731
    adj_in_fy = ('SUMIFS(GL_Adj1Amt,GL_Adj1Month,">=1",GL_Adj1Month,"<=12")'
                 '+SUMIFS(GL_Adj2Amt,GL_Adj2Month,">=1",GL_Adj2Month,"<=12")')
    ok = 'GL_Approved,"Yes"'
    appr_in_fy = (f'SUMIFS(GL_Adj1Amt,GL_Adj1Month,">=1",GL_Adj1Month,"<=12",{ok})'
                  f'+SUMIFS(GL_Adj2Amt,GL_Adj2Month,">=1",GL_Adj2Month,"<=12",{ok})'
                  f'+SUMIFS(GL_RAdj1Amt,{ok})+SUMIFS(GL_RAdj2Amt,{ok})')
    budget_rev = (f"Drivers!$P${mrow['Installation projects completed']}*{rate['Average installation project value']}"
                  f"+Drivers!$P${mrow['Service calls']}*({rate['Average service ticket']}+{rate['Parts sold per service call']})")
    e = SUMMARY_TABLE_TOP + SUMMARY_ITEMS.index("EBITDA")
    eb, er, ea = (f"Budget!$P${ROW['EBITDA']}", f"Actuals!$P${ROW['EBITDA']}", f"Adjusted!$P${ROW['EBITDA']}")
    err_ranges = ["Budget!$D$8:$P$28", "Actuals!$D$8:$P$28", "Adjusted!$D$8:$P$28", "Approved!$D$8:$P$28",
                  "Variance!$C$8:$K$28", f"Bridge!$C$7:$C${contrib_rows[AFTER]}",
                  f"GL_Detail!$D${gl_first}:$AM${gl_cap}"]
    checks = [
        ("Every ledger account maps to a P&L line", '=COUNTIF(GL_Line,"Unmapped")', "0"),
        ("Every counterparty is in the counterparty master", '=COUNTIF(GL_Detail!$O:$O,"Unknown")', "0"),
        ("Import: ledger postings agree to the source extract count", "=GL_N", "=Src_Count"),
        ("Import: ledger dollars agree to the source extract total", "=SUM(GL_Amount)", "=Src_Total"),
        (f"No postings below the formula area (row {gl_cap})",
         f"=COUNTA(GL_Detail!$B${gl_cap + 1}:$B${gl_cap + 20000})", "0"),
        ("Reported P&L equals the ledger total", f"={grid_sum('Actuals')}", "=SUM(GL_Amount)"),
        ("P&L after proposed adjustments equals reported plus in-year proposed adjustments",
         f"={grid_sum('Adjusted')}", f"={grid_sum('Actuals')}+{adj_in_fy}"),
        ("P&L after approved adjustments equals reported plus in-year approved adjustments",
         f"={grid_sum('Approved')}", f"={grid_sum('Actuals')}+{appr_in_fy}"),
        ("Budget revenue agrees to the drivers", f"=Budget!$P${ROW['Total revenue']}", f"={budget_rev}"),
        ("Bridge steps add up to EBITDA after proposed adjustments", f"=Bridge!$C${bridge_rows[AFTER]}", f"={ea}"),
        ("Bridge ends at reported EBITDA", f"=Bridge!$C${bridge_rows['Reported EBITDA']}", f"={er}"),
        ("Contribution view adds up to EBITDA after proposed adjustments", f"=Bridge!$C${contrib_rows[AFTER]}",
         f"={ea}"),
        ("Summary full-year variances tie to the annual P&L, in every Variance view",
         f"=Summary!$F${e}+Summary!$G${e}", f"=({er}-{eb})+({ea}-{eb})"),
        ("Summary variance chart ties to the annual P&L, in every Variance view",
         "=ROUND(SUM(Summary!$Q$7:$Q$20)*1000,0)", f"=ROUND({er}-{eb},0)"),
        ("Proposed EBITDA effect equals EBITDA after proposed adjustments less reported", "=SUM(GL_Effect)",
         f"={ea}-{er}"),
        ("Approved EBITDA effect equals EBITDA after approved adjustments less reported", "=SUM(GL_ApprEffect)",
         f"=Approved!$P${ROW['EBITDA']}-{er}"),
        ("No formula errors on calculation and output sheets, including spare ledger rows",
         "=" + "+".join(f"SUMPRODUCT(--ISERROR({r}))" for r in err_ranges), "0"),
    ]
    for i, (label, value, expected) in enumerate(checks):
        r = 7 + i
        ws.cell(row=r, column=2, value=label).font = F_BASE
        for cc, v in ((3, value), (4, expected)):
            c = ws.cell(row=r, column=cc, value=v if str(v).startswith("=") else int(v))
            c.font, c.number_format = F_BASE, USD
        c = ws.cell(row=r, column=5, value=f"=ROUND(C{r}-D{r},2)")
        c.number_format, c.font = '#,##0.00;(#,##0.00);"-"', F_BASE
        c = ws.cell(row=r, column=6, value=f'=IF(ABS(E{r})<0.5,"OK","ERROR")')
        c.alignment, c.font = CENTER, F_BASE
        for cc in range(2, 7):
            ws.cell(row=r, column=cc).border = B_ROW
    last = 6 + len(checks)
    r = last + 2
    ws.cell(row=r, column=2, value="Overall model status").font = F_BOLD
    c = ws.cell(row=r, column=6, value=f'=IF(COUNTIF(F7:F{last},"OK")={len(checks)},"OK","ERROR")')
    c.font, c.alignment = F_BOLD, CENTER
    _name(wb, "ModelStatus", f"Checks!$F${r}")
    for rng in (f"F7:F{last}", f"F{r}"):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'],
                                      font=Font(name=FONT, color="FFFFFF", bold=True), fill=PatternFill("solid", fgColor=GOOD)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"ERROR"'],
                                      font=Font(name=FONT, color="FFFFFF", bold=True), fill=PatternFill("solid", fgColor=BAD)))
    return len(checks)


FINDINGS = [
    ("Duplicate", "Same supplier, invoice number and amount as an earlier entry (prefixes and leading zeros ignored)"),
    ("Unreversed accrual", "Accrual with no reversal the following month, so the cost is counted twice"),
    ("Misposted", "Posted to an account other than the supplier's expected account"),
    ("Cut-off", "Supplier invoice booked in a different month from the service, with no accrual"),
]
REVIEW_FLAGS = [
    ("Possible duplicate", "Same supplier, amount and service date as an earlier invoice, under a different invoice number"),
    ("Invoice no. reused", "Same supplier and invoice number as another posting, at a different amount"),
    ("Card line: check account", "Card purchase whose description fits another account (see COA review words)"),
]


def _summary(wb):
    ws = wb.create_sheet("Summary", 1)
    _title(ws, "Summary of findings", f"Budget vs actual review, FY{C.FY}, $000", TAB_OUT)
    for c, w in zip("BCDEFGH", [30, 13, 13, 13, 13, 13, 13]):
        ws.column_dimensions[c].width = w
    ws["B6"] = f"FY{C.FY}, $000"
    ws["B6"].font = F_SMALL
    eb, ea, er, ep = (f"Budget!$P${ROW['EBITDA']}", f"Adjusted!$P${ROW['EBITDA']}", f"Actuals!$P${ROW['EBITDA']}",
                      f"Approved!$P${ROW['EBITDA']}")
    kpis = [
        ("Budget EBITDA", f"={eb}", K),
        ("Reported EBITDA", f"={er}", K),
        ("EBITDA after proposed adjustments", f"={ea}", K),
        ("Reported shortfall", f"={er}-{eb}", K),
        ("Share of shortfall from proposed adjustments", f"=IFERROR(({er}-{ea})/({er}-{eb}),0)", PCT),
        ("Model checks", "=ModelStatus", "@"),
    ]
    for i, (label, f, fmt) in enumerate(kpis):
        cc = 3 + i
        a = ws.cell(row=6, column=cc, value=label)
        a.font, a.fill, a.alignment = F_SMALL, FILL_KPI, Alignment(wrap_text=True, vertical="top")
        b = ws.cell(row=7, column=cc, value=f)
        b.font = Font(name=FONT, size=16, bold=True, color=RUST if i == 4 else INK)
        b.fill, b.number_format, b.alignment = FILL_KPI, fmt, Alignment(horizontal="left")
    ws.row_dimensions[6].height = 38
    ws.row_dimensions[7].height = 28
    ws.conditional_formatting.add("H7", CellIsRule(operator="equal", formula=['"OK"'], font=Font(name=FONT, size=16, bold=True, color=GOOD)))
    ws.conditional_formatting.add("H7", CellIsRule(operator="equal", formula=['"ERROR"'], font=Font(name=FONT, size=16, bold=True, color=BAD)))
    flagged = 'COUNTIF(GL_Finding,"?*")+COUNTIF(GL_Review,"Possible duplicate")+COUNTIF(GL_Review,"Card line: check account")'
    ws["B8"] = (f'="After approved adjustments only: EBITDA $"&TEXT({ep}/1000000,"0.00")&"m, "&TEXT(IFERROR(({er}-{ep})'
                f'/({er}-{eb}),0),"0.0%")&" of the shortfall. "&COUNTIF(GL_Approved,"Yes")&" postings approved of "'
                f'&({flagged})&" with a proposed or drafted adjustment."')
    ws["B8"].font = F_NOTE

    # Key messages, written as formulas so they always match the numbers.
    _section(ws, "B9", "Key messages")
    worst = lambda k: (f'INDEX(Step_Name,MATCH(SMALL(Step_Amt,{k}),Step_Amt,0))&" ($"&'  # noqa: E731
                       f'TEXT(-SMALL(Step_Amt,{k})/1000000,"0.00")&"m)"')
    best = 'INDEX(Step_Name,MATCH(LARGE(Step_Amt,1),Step_Amt,0))&" (+$"&TEXT(LARGE(Step_Amt,1)/1000000,"0.00")&"m)"'
    msgs = [
        f'="Reported EBITDA of $"&TEXT({er}/1000000,"0.0")&"m is $"&TEXT(ABS({er}-{eb})/1000000,"0.0")&"m "&IF({er}<{eb},"below","above")&" budget."',
        f'="Proposed adjustments account for $"&TEXT(ABS({er}-{ea})/1000000,"0.0")&"m of that gap: "&COUNTIF(GL_Finding,"?*")'
        f'&" postings flagged by the original rules, and "&COUNTIF(GL_Review,"?*")&" more routed for review. None is final until approved."',
        f'="After proposed adjustments EBITDA is $"&TEXT(ABS({ea}-{eb})/1000000,"0.0")&"m "&IF({ea}<{eb},"below","above")'
        f'&" budget. In the contribution view (volume at budget margins), the largest unfavourable steps are "&{worst(1)}&", "&{worst(2)}&" and "&{worst(3)}&". Largest favourable: "&{best}&"."',
    ]
    for i, m in enumerate(msgs):
        c = ws.cell(row=10 + i, column=2, value=m)
        c.font, c.alignment = F_BASE, WRAP
        ws.merge_cells(start_row=10 + i, start_column=2, end_row=10 + i, end_column=8)
        ws.row_dimensions[10 + i].height = 40 if i == 2 else 27
    ws["B8"].alignment = WRAP
    ws.merge_cells("B8:H8")
    ws.row_dimensions[8].height = 24

    # Full-year table. Always the annual P&L columns, whatever the Variance sheet shows.
    _section(ws, "B14", "Full year by P&L line")
    _head(ws, 15, 2, ["$000", "Budget", "Reported", "After proposed adj.", "Reported var", "Var after adj.",
                      "Proposed adj."])
    for cc in range(3, 9):
        ws.cell(row=15, column=cc).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    ws.row_dimensions[15].height = 26
    table_rows = {}
    for k, item in enumerate(SUMMARY_ITEMS):
        r = SUMMARY_TABLE_TOP + k
        rr = ROW[item]
        is_tot = item in SUBTOTALS or item in ("Gross profit", "EBITDA")
        sign = "1" if (item in LINES and C.SECTION[item] == "Revenue") or item in (
            "Total revenue", "Gross profit", "EBITDA") else "-1"
        ws.cell(row=r, column=2, value=item)
        vals = [f"=Budget!$P${rr}", f"=Actuals!$P${rr}", f"=Adjusted!$P${rr}",
                f"=(D{r}-C{r})*{sign}", f"=(E{r}-C{r})*{sign}", f"=F{r}-G{r}"]
        for j, v in enumerate(vals):
            c = ws.cell(row=r, column=3 + j, value=v)
            c.number_format, c.font = K, (F_BOLD if is_tot else F_BASE)
            if is_tot:
                c.border = B_GRAND if item == "EBITDA" else B_TOTAL
        lab = ws.cell(row=r, column=2)
        lab.font = F_BOLD if is_tot else F_BASE
        if is_tot:
            lab.border = B_GRAND if item == "EBITDA" else B_TOTAL
        else:
            lab.alignment = Alignment(indent=1)
        table_rows[item] = r
    r = SUMMARY_TABLE_TOP + len(SUMMARY_ITEMS)

    # Findings: original rules (adjustment proposed) and review flags (adjustment drafted, needs approval)
    fr = r + 1
    _section(ws, f"B{fr}", "Ledger findings")
    _head(ws, fr + 1, 2, ["Finding", "Postings", "Gross $000", "Proposed EBITDA effect", "Approved EBITDA effect",
                          "What the test looks for", ""], text_cols=(0, 5))
    ws.merge_cells(start_row=fr + 1, start_column=7, end_row=fr + 1, end_column=8)
    ws.row_dimensions[fr + 1].height = 26
    rr = fr + 2
    blocks = [("Original rules: flagged, adjustment proposed", FINDINGS, "GL_Finding", True),
              ("Review flags: routed for review, adjustment drafted, counts only once approved", REVIEW_FLAGS,
               "GL_Review", False)]
    total_rows = []
    for title, items, rng, proposed in blocks:
        ws.cell(row=rr, column=2, value=title).font = F_NOTE
        rr += 1
        for name, what in items:
            ws.cell(row=rr, column=2, value=name).font = F_BASE
            count = (f'=COUNTIF({rng},B{rr})' if name != "Possible duplicate"
                     else f'=COUNTIF({rng},B{rr})+COUNTIF({rng},B{rr}&" (first entry)")')
            cells = ((3, count, NUM), (4, f'=SUMIF({rng},B{rr},GL_Amount)', K),
                     (5, f'=SUMIF({rng},B{rr},GL_Effect)' if proposed else "=0", K),
                     (6, f'=SUMIF({rng},B{rr},GL_ApprEffect)', K))
            for cc, v, fmt in cells:
                c = ws.cell(row=rr, column=cc, value=v)
                c.font, c.number_format = F_BASE, fmt
                c.alignment = Alignment(vertical="center")
            c = ws.cell(row=rr, column=7, value=what)
            c.font, c.alignment = F_NOTE, Alignment(wrap_text=True, vertical="center")
            ws.cell(row=rr, column=2).alignment = Alignment(vertical="center", indent=1)
            ws.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=8)
            ws.row_dimensions[rr].height = 30
            total_rows.append(rr)
            rr += 1
    tr = rr
    ws.cell(row=tr, column=2, value="Total").font = F_BOLD
    for cc, fmt in ((3, NUM), (4, K), (5, K), (6, K)):
        L = col(cc)
        c = ws.cell(row=tr, column=cc, value="=" + "+".join(f"{L}{x}" for x in total_rows))
        c.font, c.number_format, c.border = F_BOLD, fmt, B_TOTAL
    ws.cell(row=tr, column=2).border = B_TOTAL

    # Budget accuracy
    ar = tr + 2
    _section(ws, f"B{ar}", "Budget accuracy, full year (1 - |actual - budget| / actual)")
    _head(ws, ar + 1, 2, ["Measure", "Reported", "After proposed adj.", "Change"])
    for i, item in enumerate(["Total revenue", "Total cost of sales", "Total operating expenses", "EBITDA"]):
        r2 = ar + 2 + i
        p_ = ROW[item]
        ws.cell(row=r2, column=2, value=item).font = F_BASE
        for cc, s_ in ((3, "Actuals"), (4, "Adjusted")):
            c = ws.cell(row=r2, column=cc, value=f"=1-ABS({s_}!$P${p_}-Budget!$P${p_})/ABS({s_}!$P${p_})")
            c.font, c.number_format = F_BASE, PCT
        c = ws.cell(row=r2, column=5, value=f"=D{r2}-C{r2}")
        c.font, c.number_format = F_BASE, PCT

    # Charts and their data (to the right of the print area)
    cr = ar + 8
    _section(ws, f"B{cr}", "Charts")
    ws.column_dimensions["I"].width = 4
    ws.column_dimensions["J"].width = 4
    for c, w in zip("KLMN", [22, 11, 11, 11]):
        ws.column_dimensions[c].width = w
    dr = 6
    _section(ws, "K5", "Chart data, $000")
    _head(ws, dr, 11, ["Month", "Budget", "Reported", "After proposed adj."])
    for j, m in enumerate(C.MONTH_LABELS):
        r2 = dr + 1 + j
        L = MONTH_COLS[j]
        ws.cell(row=r2, column=11, value=m).font = F_SMALL
        for cc, s_ in ((12, "Budget"), (13, "Actuals"), (14, "Adjusted")):
            c = ws.cell(row=r2, column=cc, value=f"={s_}!{L}{ROW['EBITDA']}/1000")
            c.font, c.number_format = F_SMALL, NUM
    lc = LineChart()
    lc.title = f"Monthly EBITDA, FY{C.FY} ($000)"
    lc.add_data(Reference(ws, min_col=12, max_col=14, min_row=dr, max_row=dr + 12), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=11, min_row=dr + 1, max_row=dr + 12))
    for s_, color, dash in zip(lc.series, [GREY, RUST, INK], ["dash", "solid", "solid"]):
        s_.graphicalProperties.line.solidFill = color
        s_.graphicalProperties.line.width = 22000
        s_.graphicalProperties.line.dashStyle = dash
        s_.smooth = False
    lc.y_axis.numFmt = "#,##0"
    lc.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=LINE_GREY))
    lc.x_axis.delete = False
    lc.y_axis.delete = False
    lc.legend.position = "b"
    lc.height, lc.width = 7.5, 20
    ws.add_chart(lc, f"B{cr + 1}")

    vr = dr
    ws.column_dimensions["O"].width = 4
    for c, w in zip("PQR", [22, 11, 11]):
        ws.column_dimensions[c].width = w
    _section(ws, "P5", "Chart data, full-year variance by line, $000")
    _head(ws, vr, 16, ["Line", "Reported variance", "Variance after adj."])
    for j, item in enumerate(LINES):
        r2 = vr + 1 + j
        ws.cell(row=r2, column=16, value=item).font = F_SMALL
        src = table_rows[item]
        for cc, L in ((17, "F"), (18, "G")):
            c = ws.cell(row=r2, column=cc, value=f"={L}{src}/1000")
            c.font, c.number_format = F_SMALL, NUM
    bc = BarChart()
    bc.type = "bar"
    bc.title = "Full-year variance by line, profit impact ($000)"
    bc.add_data(Reference(ws, min_col=17, max_col=18, min_row=vr, max_row=vr + len(LINES)), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=16, min_row=vr + 1, max_row=vr + len(LINES)))
    for s_, color in zip(bc.series, [RUST, INK]):
        s_.graphicalProperties = GraphicalProperties(solidFill=color)
        s_.graphicalProperties.line = LineProperties(solidFill=color)
    bc.x_axis.scaling.orientation = "maxMin"
    bc.x_axis.tickLblPos = "low"
    bc.y_axis.numFmt = "#,##0"
    bc.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=LINE_GREY))
    bc.x_axis.delete = False
    bc.y_axis.delete = False
    bc.legend.position = "b"
    bc.gapWidth = 60
    bc.height, bc.width = 9.5, 20
    ws.add_chart(bc, f"B{cr + 17}")
    ws.print_area = f"A1:H{cr + 36}"
    ws.row_breaks.append(Break(id=fr - 1))
    ws.row_breaks.append(Break(id=cr - 1))
    ws.freeze_panes = "A6"
    return dict(table=table_rows, findings_top=fr, accuracy=ar)


CONTENTS = [
    ("Summary", "Output", "Headline results, findings, budget accuracy and charts"),
    ("Variance", "Output", "Budget vs actual by line for any month or year to date, reported and after proposed adjustments"),
    ("Bridge", "Output", "Budget to reported EBITDA, plus a contribution view that flexes costs with units"),
    ("Checks", "Output", "Integrity tests that must pass before results are used"),
    ("Budget", "Calculation", "Monthly budget P&L built from the drivers"),
    ("Actuals", "Calculation", "Monthly P&L as posted in the ledger"),
    ("Adjusted", "Calculation", "Monthly P&L after proposed adjustments, approved or not"),
    ("Approved", "Calculation", "Monthly P&L after approved adjustments only"),
    ("Drivers", "Input", "Budget assumptions and review thresholds"),
    ("Ops_Actuals", "Data", "Actual volumes, hours and pay rates from operations"),
    ("GL_Detail", "Data and tests", "Every P&L posting: four original tests, three review flags, approvals"),
    ("COA", "Data", "Chart of accounts mapping"),
    ("Counterparties", "Data", "Expected account for each supplier"),
]


def _cover(wb):
    ws = wb.active
    ws.title = "Cover"
    ws.sheet_properties.tabColor = RUST
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 80
    ws["B3"] = C.COMPANY
    ws["B3"].font = Font(name=FONT, size=11, color=MUTED)
    ws["B4"] = f"Budget vs actual review, FY{C.FY}"
    ws["B4"].font = Font(name=FONT, size=22, bold=True, color=INK)
    ws["B5"] = "Off Plan: finding the variances that are bookkeeping, not performance"
    ws["B5"].font = Font(name=FONT, size=11, color=INK)
    for cc in "BCD":
        ws[f"{cc}6"].border = B_RULE
    ws["B8"] = "Model status"
    ws["B8"].font = F_BOLD
    ws["C8"] = "=ModelStatus"
    ws["C8"].font = F_BOLD
    ws["C8"].alignment = CENTER
    ws.conditional_formatting.add("C8", CellIsRule(operator="equal", formula=['"OK"'],
                                  font=Font(name=FONT, color="FFFFFF", bold=True), fill=PatternFill("solid", fgColor=GOOD)))
    ws.conditional_formatting.add("C8", CellIsRule(operator="equal", formula=['"ERROR"'],
                                  font=Font(name=FONT, color="FFFFFF", bold=True), fill=PatternFill("solid", fgColor=BAD)))
    ws["D8"] = "All integrity checks on the Checks sheet must show OK."
    ws["D8"].font = F_NOTE
    info = [("Prepared by", "Emmanuel Odubote"), ("Version", "1.2, November 26, 2026"),
            ("Data cutoff", f"December 31, {C.FY} (synthetic case cutoff: postings to the end of the fiscal year)"),
            ("Data", "Synthetic. The company, suppliers and all figures are fictional."),
            ("Units", "US dollars. Output sheets show $000 unless stated.")]
    for i, (k, v) in enumerate(info):
        ws.cell(row=10 + i, column=2, value=k).font = F_BOLD
        ws.cell(row=10 + i, column=3, value=v).font = F_BASE
    _section(ws, "B16", "Contents")
    _head(ws, 17, 2, ["Sheet", "Type", "Purpose"], text_cols=(0, 1, 2))
    for i, (sheet, kind, purpose) in enumerate(CONTENTS):
        r = 18 + i
        c = ws.cell(row=r, column=2, value=sheet)
        c.hyperlink, c.font = f"#'{sheet}'!A1", F_LINK
        ws.cell(row=r, column=3, value=kind).font = F_BASE
        ws.cell(row=r, column=4, value=purpose).font = F_BASE
        for cc in range(2, 5):
            ws.cell(row=r, column=cc).border = B_ROW
    lr = 18 + len(CONTENTS) + 1
    _section(ws, f"B{lr}", "Conventions")
    conv = [
        ("1,234", F_INPUT, FILL_INPUT, "Input: change only on Drivers, Variance, GL_Detail (control totals, approvals) and COA"),
        ("1,234", F_BASE, None, "Formula: do not overwrite"),
        ("(1,234)", F_BASE, None, "Negative values in parentheses. Variances shown as profit impact: positive is favourable"),
        ("Note", F_NOTE, None, "Explanatory note"),
    ]
    for i, (sample, font, fill, text) in enumerate(conv):
        r = lr + 1 + i
        c = ws.cell(row=r, column=2, value=sample)
        c.font, c.alignment = font, CENTER
        if fill:
            c.fill = fill
        ws.cell(row=r, column=3, value=text).font = F_BASE
    sr = lr + 6
    _section(ws, f"B{sr}", "Scope and limitations")
    lim = [
        "The four original tests miss a duplicate re-keyed under a different invoice number and a card purchase coded to the "
        "wrong account. Three review flags (v1.2) route both for review; their drafted adjustments count only once approved.",
        "Proposed adjustments are for review. They are not posted to the ledger. Results are shown after proposed adjustments "
        "and, separately, after approved adjustments only (column AF on GL_Detail).",
        "The bridge splits revenue into volume and price, and labor into volume, efficiency and pay rate, at budget rates. "
        "Revenue-impact lines are revenue; the contribution view shows volume at budget contribution.",
        '="Posting dates are simulated: "&TEXT(SUMPRODUCT(--(WEEKDAY(GL_PostDate,2)>5))/GL_N,"0.0%")&" of postings fall on '
        'weekends, and the cut-off test has not been tried against real invoice lags."',
    ]
    for i, t in enumerate(lim):
        c = ws.cell(row=sr + 1 + i, column=2, value=t)
        c.font, c.alignment = F_BASE, WRAP
        ws.merge_cells(start_row=sr + 1 + i, start_column=2, end_row=sr + 1 + i, end_column=4)
        ws.row_dimensions[sr + 1 + i].height = 28


def write(ds: Dataset, path):
    wb = Workbook()
    _cover(wb)
    mrow, rate = _drivers(wb)
    hours_row = _budget(wb, mrow, rate)
    _actuals(wb)
    _adjusted(wb)
    _variance(wb)
    orow = _ops(wb, ds)
    _coa(wb)
    _parties(wb)
    _approved(wb)
    gl_first, gl_last, gl_cap = _gl(wb, ds)
    bridge_rows, contrib_rows = _bridge(wb, mrow, rate, orow, hours_row)
    _checks(wb, mrow, rate, bridge_rows, contrib_rows, gl_first, gl_cap)
    _summary(wb)
    order = ["Cover", "Summary", "Variance", "Bridge", "Checks", "Budget", "Actuals", "Adjusted", "Approved",
             "Drivers", "Ops_Actuals", "GL_Detail", "COA", "Counterparties"]
    wb._sheets = [wb[n] for n in order]
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 90
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.left.text = f"{C.COMPANY} (fictional). Synthetic data."
        ws.oddFooter.right.text = "&A  |  Page &P of &N"
    # Excel and LibreOffice ignore manual page breaks under "fit to pages", so the sheets with charts
    # print at a fixed scale and break where we put the breaks.
    for name in ("Summary", "Bridge"):
        ws = wb[name]
        ws.sheet_properties.pageSetUpPr.fitToPage = False
        ws.page_setup.scale = 72
    wb["Cover"].page_setup.fitToHeight = 1
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(path)
