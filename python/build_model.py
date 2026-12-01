"""
Demand & Purchase Planning — builds the Excel model with live formulas.
Julia Mosina · 2026 · all data synthetic (NDA-safe).

Flow: sales history -> seasonal forecast (with a 2020 backtest) -> component requirements
(bill of materials) -> purchase plan per component (MOQ, order multiple, lead time, safety
stock) -> chipset shortage scenario.
Run generate_data.py first; recalculate the saved file in Excel.
"""
import os

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(__file__)
DATA = os.path.join(HERE, "..", "data")
OUT = os.path.join(HERE, "..", "Demand_Purchase_Planning.xlsx")
sales = pd.read_csv(os.path.join(DATA, "sales_history.csv"))
comp = pd.read_csv(os.path.join(DATA, "components.csv"))
hist = sales.pivot(index="month", columns="model", values="units").reset_index().sort_values("month")

F = "Arial"
BLUE, BLACK, GREEN = Font(name=F, color="0000FF"), Font(name=F, color="000000"), Font(name=F, color="008000")
BOLD, GREY, NOTE = Font(name=F, bold=True), Font(name=F, color="64748B"), Font(name=F, italic=True, color="64748B")
RED = Font(name=F, bold=True, color="B91C1C")
TITLE = Font(name=F, bold=True, size=14, color="1A4A9A")
HEAD = Font(name=F, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1A4A9A")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
TOTAL_FILL = PatternFill("solid", fgColor="E8F1F5")
BLOCK_FILL = PatternFill("solid", fgColor="F1F5F9")
THIN = Side(style="thin", color="D5DDE3")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
EUR0, EUR2 = '€#,##0;(€#,##0);-', '€#,##0.00'
PCT, PCT0, INT = '0.0%;(0.0%);-', '0%;(0%);-', '#,##0;(#,##0);-'
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

wb = Workbook()


def header(ws, row, labels, start=1):
    for i, lbl in enumerate(labels, start):
        c = ws.cell(row=row, column=i, value=lbl)
        c.font, c.fill, c.border = HEAD, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32


def setw(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def put(ws, ref, value, font=BLACK, fmt=None, fill=None, border=True, wrap=False):
    c = ws[ref]
    c.value, c.font = value, font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def titles(ws, title, sub):
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = sub; ws["A2"].font = NOTE


# =========================================================== Assumptions
a = wb.active
a.title = "Assumptions"
setw(a, [50, 14, 70])
titles(a, "Assumptions — edit blue cells",
       "Blue = input you can change · Black = formula · Green = link to another sheet · Yellow = key assumption")
header(a, 4, ["Assumption", "Value", "Note"])
ASSUMP = [
    ("z", "Service level z-value", 1.65, '0.00', "≈95% cycle service level for safety stock", True),
    ("wpm", "Weeks per month", 4.33, '0.00', "Converts supplier lead times to planning months", False),
    ("hold", "Inventory holding cost (per year)", 0.20, PCT0, "Capital, storage, obsolescence", False),
    ("sig", "Forecast error → demand σ factor", 1.25, '0.00', "σ ≈ 1.25 × MAPE (normal-error rule of thumb)", False),
    ("m4k", "Lost margin per 4K box not sold (EUR)", 14, EUR0, "Contribution margin lost if a box cannot be built", True),
    ("lt_s", "Chipset lead time in shortage (weeks)", 30, '0', "Normal lead time is on the Components sheet", True),
    ("alloc", "Chipset allocation in shortage", 0.70, PCT0, "Share of requested quantity the supplier confirms", True),
    ("a_start", "Allocation starts (month of 2021)", 8, '0', "2021 global chip shortage hits the Q4 peak", True),
    ("a_len", "Allocation lasts (months)", 5, '0', "", False),
    ("ss_share", "Second source: share of 4K chipset volume", 0.30, PCT0, "Supplier E (Chipset 2nd), already qualified for HD", False),
    ("ss_prem", "Second source: price premium", 0.04, PCT0, "vs the main chipset supplier", False),
    ("ss_qual", "Second source: qualification cost (EUR)", 40000, EUR0, "Samples, testing, certification for the 4K model", False),
    ("held", "Pre-buy: average months the extra stock is held", 4, '0', "Stock bought before allocation and used in the peak", False),
]
A = {}
for i, (key, lbl, val, fmt, note, isk) in enumerate(ASSUMP, start=5):
    put(a, f"A{i}", lbl); put(a, f"B{i}", val, BLUE, fmt, KEY_FILL if isk else None); put(a, f"C{i}", note, GREY)
    A[key] = f"Assumptions!$B${i}"

# =========================================================== Sales History (+ helper columns)
h = wb.create_sheet("Sales History")
setw(h, [10, 7, 8, 6, 11, 11, 11, 10, 10, 12, 12, 10, 10, 12, 12])
titles(h, "Sales history 2018–2020 (units per month)",
       "Grey columns are helpers for the forecast: monthly ratio to the year's average, seasonal index, deseasonalised units.")
header(h, 4, ["Month", "Year", "Month #", "t", "HD units", "4K units", "Total",
              "HD ratio", "4K ratio", "HD deseas.", "4K deseas.", "HD index (backtest)", "4K index (backtest)",
              "HD deseas. (backtest)", "4K deseas. (backtest)"])
H0 = 5
HN = H0 + len(hist) - 1
for i, row in enumerate(hist.itertuples(index=False), start=H0):
    month = row[0]
    put(h, f"A{i}", month); put(h, f"B{i}", int(month[:4]), fmt='0'); put(h, f"C{i}", int(month[5:]), fmt='0')
    put(h, f"D{i}", i - H0 + 1, fmt='0')
    put(h, f"E{i}", int(row[2]), BLUE, INT); put(h, f"F{i}", int(row[1]), BLUE, INT)   # columns: month, 4K, HD
    put(h, f"G{i}", f"=E{i}+F{i}", fmt=INT)
    put(h, f"H{i}", f"=E{i}/AVERAGEIF($B${H0}:$B${HN},B{i},$E${H0}:$E${HN})", GREY, '0.000')
    put(h, f"I{i}", f"=F{i}/AVERAGEIF($B${H0}:$B${HN},B{i},$F${H0}:$F${HN})", GREY, '0.000')
    put(h, f"J{i}", f"=E{i}/INDEX(Forecast!$D$6:$D$17,C{i})", GREY, INT)
    put(h, f"K{i}", f"=F{i}/INDEX(Forecast!$F$6:$F$17,C{i})", GREY, INT)
    put(h, f"L{i}", f"=INDEX(Forecast!$H$6:$H$17,C{i})", GREY, '0.000')
    put(h, f"M{i}", f"=INDEX(Forecast!$J$6:$J$17,C{i})", GREY, '0.000')
    put(h, f"N{i}", f"=E{i}/L{i}", GREY, INT)
    put(h, f"O{i}", f"=F{i}/M{i}", GREY, INT)
assert hist.columns.tolist() == ["month", "4K", "HD"]
HR = lambda col, r1=H0, r2=HN: f"'Sales History'!${col}${r1}:${col}${r2}"
BT_END = H0 + 23  # last row of 2019 (t = 24)

# =========================================================== Forecast
fc = wb.create_sheet("Forecast")
setw(fc, [12, 8, 12, 10, 12, 10, 13, 11, 13, 11, 4, 12])
titles(fc, "Demand forecast: seasonal index × linear trend",
       "Classical decomposition. Seasonal index = average ratio of a month to its year's average; trend fitted on deseasonalised units.")
header(fc, 4, ["Month #", "Month", "HD index (raw)", "HD index", "4K index (raw)", "4K index",
               "HD idx backtest (raw)", "HD idx backtest", "4K idx backtest (raw)", "4K idx backtest"])
for m in range(1, 13):
    r = 5 + m
    put(fc, f"A{r}", m, fmt='0'); put(fc, f"B{r}", MONTHS[m - 1])
    put(fc, f"C{r}", f"=AVERAGEIF({HR('C')},A{r},{HR('H')})", fmt='0.000')
    put(fc, f"D{r}", f"=C{r}/AVERAGE($C$6:$C$17)", BOLD, '0.000')
    put(fc, f"E{r}", f"=AVERAGEIF({HR('C')},A{r},{HR('I')})", fmt='0.000')
    put(fc, f"F{r}", f"=E{r}/AVERAGE($E$6:$E$17)", BOLD, '0.000')
    put(fc, f"G{r}", f'=AVERAGEIFS({HR("H")},{HR("C")},A{r},{HR("B")},"<2020")', fmt='0.000')
    put(fc, f"H{r}", f"=G{r}/AVERAGE($G$6:$G$17)", fmt='0.000')
    put(fc, f"I{r}", f'=AVERAGEIFS({HR("I")},{HR("C")},A{r},{HR("B")},"<2020")', fmt='0.000')
    put(fc, f"J{r}", f"=I{r}/AVERAGE($I$6:$I$17)", fmt='0.000')
put(fc, "A6", 1, fmt='0')
# trend parameters (row 20-23)
header(fc, 19, ["Trend", "", "Slope (units / month)", "Intercept", "Fitted on"])
TREND = [("HD", "J", f"'Sales History'!$D${H0}:$D${HN}", HN, "2018–2020"),
         ("4K", "K", f"'Sales History'!$D${H0}:$D${HN}", HN, "2018–2020"),
         ("HD backtest", "N", f"'Sales History'!$D${H0}:$D${BT_END}", BT_END, "2018–2019"),
         ("4K backtest", "O", f"'Sales History'!$D${H0}:$D${BT_END}", BT_END, "2018–2019")]
for i, (lbl, col, xr, end, fit) in enumerate(TREND, start=20):
    yr = f"'Sales History'!${col}${H0}:${col}${end}"
    put(fc, f"A{i}", lbl, BOLD); put(fc, f"B{i}", None)
    put(fc, f"C{i}", f"=SLOPE({yr},{xr})", fmt='#,##0.0'); put(fc, f"D{i}", f"=INTERCEPT({yr},{xr})", fmt=INT)
    put(fc, f"E{i}", fit)
# forecast table 2021 + Jan 2022 (rows 27..39)
put(fc, "A25", "Forecast 2021 (and Jan 2022 for the last month's requirement)", BOLD, border=False)
header(fc, 26, ["Month", "t", "Month #", "HD forecast", "4K forecast", "Total"])
FC0 = 27
for j in range(13):
    r = FC0 + j
    y, m = (2021, j + 1) if j < 12 else (2022, 1)
    put(fc, f"A{r}", f"{y}-{m:02d}"); put(fc, f"B{r}", 37 + j, fmt='0'); put(fc, f"C{r}", m, fmt='0')
    put(fc, f"D{r}", f"=ROUND(($D$20+$C$20*B{r})*INDEX($D$6:$D$17,C{r}),-2)", BOLD, INT)
    put(fc, f"E{r}", f"=ROUND(($D$21+$C$21*B{r})*INDEX($F$6:$F$17,C{r}),-2)", BOLD, INT)
    put(fc, f"F{r}", f"=D{r}+E{r}", fmt=INT)
put(fc, "A40", "Total 2021", BOLD, fill=TOTAL_FILL)
for col in "BC":
    put(fc, f"{col}40", None, fill=TOTAL_FILL)
for col in "DEF":
    put(fc, f"{col}40", f"=SUM({col}{FC0}:{col}{FC0 + 11})", BOLD, INT, TOTAL_FILL)
put(fc, "A41", "Growth vs 2020")
for col, hc in zip("DEF", "EFG"):
    put(fc, f"{col}41", f"={col}40/SUMIF({HR('B')},2020,{HR(hc)})-1", fmt=PCT)
# backtest (rows 45..56)
put(fc, "A43", "Backtest: model fitted on 2018–2019, forecast for 2020 compared with actual sales", BOLD, border=False)
header(fc, 44, ["Month", "t", "Month #", "HD actual", "HD forecast", "HD error %", "4K actual", "4K forecast", "4K error %"])
BT0 = 45
for j in range(12):
    r, hr = BT0 + j, H0 + 24 + j
    put(fc, f"A{r}", f"2020-{j + 1:02d}"); put(fc, f"B{r}", 25 + j, fmt='0'); put(fc, f"C{r}", j + 1, fmt='0')
    put(fc, f"D{r}", f"='Sales History'!E{hr}", GREEN, INT)
    put(fc, f"E{r}", f"=ROUND(($D$22+$C$22*B{r})*INDEX($H$6:$H$17,C{r}),-2)", fmt=INT)
    put(fc, f"F{r}", f"=E{r}/D{r}-1", fmt=PCT)
    put(fc, f"G{r}", f"='Sales History'!F{hr}", GREEN, INT)
    put(fc, f"H{r}", f"=ROUND(($D$23+$C$23*B{r})*INDEX($J$6:$J$17,C{r}),-2)", fmt=INT)
    put(fc, f"I{r}", f"=H{r}/G{r}-1", fmt=PCT)
put(fc, "A57", "MAPE", BOLD, fill=TOTAL_FILL)
put(fc, "F57", f"=SUMPRODUCT(ABS(F{BT0}:F{BT0 + 11}))/12", BOLD, PCT, TOTAL_FILL)
put(fc, "I57", f"=SUMPRODUCT(ABS(I{BT0}:I{BT0 + 11}))/12", BOLD, PCT, TOTAL_FILL)
put(fc, "A58", "Bias (sum forecast / sum actual − 1)")
put(fc, "F58", f"=SUM(E{BT0}:E{BT0 + 11})/SUM(D{BT0}:D{BT0 + 11})-1", fmt=PCT)
put(fc, "I58", f"=SUM(H{BT0}:H{BT0 + 11})/SUM(G{BT0}:G{BT0 + 11})-1", fmt=PCT)
for col in "BCDEGH":
    put(fc, f"{col}57", None, fill=TOTAL_FILL)
MAPE_HD, MAPE_4K = "Forecast!$F$57", "Forecast!$I$57"
# timeline for the chart (rows 62..109)
put(fc, "A60", "Chart data: actual 2018–2020 and forecast 2021", GREY, border=False)
header(fc, 61, ["Month", "HD actual", "HD forecast", "4K actual", "4K forecast"])
TL0 = 62
for t in range(48):
    r = TL0 + t
    if t < 36:
        put(fc, f"A{r}", f"='Sales History'!A{H0 + t}", GREY)
        put(fc, f"B{r}", f"='Sales History'!E{H0 + t}", GREY, INT); put(fc, f"C{r}", "=NA()", GREY)
        put(fc, f"D{r}", f"='Sales History'!F{H0 + t}", GREY, INT); put(fc, f"E{r}", "=NA()", GREY)
    else:
        put(fc, f"A{r}", f"=A{FC0 + t - 36}", GREY)
        put(fc, f"B{r}", "=NA()", GREY); put(fc, f"C{r}", f"=D{FC0 + t - 36}", GREY, INT)
        put(fc, f"D{r}", "=NA()", GREY); put(fc, f"E{r}", f"=E{FC0 + t - 36}", GREY, INT)
# connect the lines at Dec 2020
put(fc, f"C{TL0 + 35}", f"=B{TL0 + 35}", GREY, INT); put(fc, f"E{TL0 + 35}", f"=D{TL0 + 35}", GREY, INT)
lc = LineChart(); lc.title = "Units per month: actual 2018–2020 and forecast 2021"
lc.add_data(Reference(fc, min_col=2, max_col=5, min_row=61, max_row=TL0 + 47), titles_from_data=True)
lc.set_categories(Reference(fc, min_col=1, min_row=TL0, max_row=TL0 + 47))
for s, col, dash in zip(lc.series, ["94A3B8", "94A3B8", "1A4A9A", "1A4A9A"], [None, "dash", None, "dash"]):
    s.graphicalProperties.line.solidFill = col; s.graphicalProperties.line.width = 25000; s.smooth = False
    if dash:
        s.graphicalProperties.line.dashStyle = dash
lc.series[2].graphicalProperties.line.solidFill = "0F766E"; lc.series[3].graphicalProperties.line.solidFill = "0F766E"
lc.series[0].graphicalProperties.line.solidFill = "E59820"; lc.series[1].graphicalProperties.line.solidFill = "E59820"
lc.y_axis.numFmt = '#,##0'; lc.y_axis.majorGridlines = None; lc.x_axis.tickLblSkip = 6
lc.x_axis.delete = False; lc.y_axis.delete = False
lc.roundedCorners = False; lc.legend.position = "b"; lc.legend.overlay = False; lc.title.overlay = False
lc.height, lc.width = 9, 20
fc.add_chart(lc, "L4")

# =========================================================== Components
c = wb.create_sheet("Components")
setw(c, [12, 24, 8, 22, 10, 10, 10, 10, 12, 12, 10, 10, 13, 11, 12])
titles(c, "Components (bill of materials: 1 of each per box) and planning parameters",
       "Blue = master data. Safety stock = z × σ × average monthly requirement × √(lead time in months), σ from the forecast backtest.")
header(c, 4, ["Item", "Description", "Used in", "Supplier", "Unit cost", "Lead time (weeks)", "MOQ",
              "Order multiple", "On hand 1 Jan 2021", "Open PO qty", "Open PO month", "Lead time (months)",
              "Avg monthly requirement", "Demand σ", "Safety stock"])
C0 = 5
CN = C0 + len(comp) - 1
for i, row in enumerate(comp.itertuples(index=False), start=C0):
    put(c, f"A{i}", row.item, BOLD); put(c, f"B{i}", row.description); put(c, f"C{i}", row.used_in)
    put(c, f"D{i}", row.supplier)
    put(c, f"E{i}", float(row.unit_cost_eur), BLUE, EUR2); put(c, f"F{i}", int(row.lead_time_weeks), BLUE, '0')
    put(c, f"G{i}", int(row.moq), BLUE, INT); put(c, f"H{i}", int(row.order_multiple), BLUE, INT)
    put(c, f"I{i}", int(row.on_hand_jan), BLUE, INT); put(c, f"J{i}", int(row.open_po_qty), BLUE, INT)
    put(c, f"K{i}", int(row.open_po_month), BLUE, '0')
    put(c, f"L{i}", f"=ROUNDUP(F{i}/{A['wpm']},0)", fmt='0')
    put(c, f"N{i}", f'=IF(C{i}="HD",{MAPE_HD},IF(C{i}="4K",{MAPE_4K},({MAPE_HD}+{MAPE_4K})/2))*{A["sig"]}', GREEN, PCT)
    put(c, f"O{i}", f"=ROUNDUP({A['z']}*N{i}*M{i}*SQRT(L{i}),-3)", BOLD, INT)

# =========================================================== Purchase Plan (MRP)
p = wb.create_sheet("Purchase Plan")
setw(p, [12, 30] + [10] * 12 + [12, 12])
titles(p, "Purchase plan 2021 — component requirements and planned orders (MRP logic)",
       "Requirement in a month = next month's sales forecast (one month for assembly). "
       "A receipt is planned when stock would fall below safety stock: at least MOQ, rounded up to the order multiple. "
       "The order is released lead-time months earlier.")
header(p, 4, ["Item", "Line"] + [f"{m} 2021" for m in MONTHS] + ["Total", "Past due"])
ROWS = ["Gross requirement", "Scheduled receipts (open POs)", "Net position before new receipt", "Planned receipt",
        "Projected stock end of month", "Planned order release", "Order value (EUR)"]
BLK = 9
REL_ROWS, VAL_ROWS, END_ROWS = [], [], []
for k, row in enumerate(comp.itertuples(index=False)):
    ci = C0 + k
    r = 6 + k * BLK
    put(p, f"A{r}", row.item, BOLD, fill=BLOCK_FILL)
    put(p, f"B{r}", f"=Components!B{ci}&\" · \"&Components!D{ci}", BOLD, fill=BLOCK_FILL)
    for col in range(3, 17):
        put(p, f"{get_column_letter(col)}{r}", None, fill=BLOCK_FILL)
    put(p, f"N{r}", "SS:", GREY, fill=BLOCK_FILL)
    put(p, f"O{r}", f"=Components!O{ci}", GREEN, INT, BLOCK_FILL)
    put(p, f"P{r}", f'="LT "&Components!L{ci}&" mo"', GREY, fill=BLOCK_FILL)
    for n, lbl in enumerate(ROWS, start=1):
        put(p, f"A{r + n}", None); put(p, f"B{r + n}", lbl)
    g, s_, b, pr, e, rel, val = (r + n for n in range(1, 8))
    for j in range(1, 13):
        col = get_column_letter(2 + j)
        prev = get_column_letter(1 + j)
        fr = FC0 + j  # next month's forecast row
        put(p, f"{col}{g}", f'=IF(Components!$C${ci}="HD",Forecast!$D${fr},IF(Components!$C${ci}="4K",Forecast!$E${fr},Forecast!$F${fr}))', fmt=INT)
        put(p, f"{col}{s_}", f"=IF(Components!$K${ci}={j},Components!$J${ci},0)", fmt=INT)
        start = f"Components!$I${ci}" if j == 1 else f"{prev}{e}"
        put(p, f"{col}{b}", f"={start}+{col}{s_}-{col}{g}", fmt=INT)
        put(p, f"{col}{pr}", f"=IF({col}{b}<Components!$O${ci},MAX(Components!$G${ci},"
                             f"CEILING(Components!$O${ci}-{col}{b},Components!$H${ci})),0)", BOLD, INT)
        put(p, f"{col}{e}", f"={col}{b}+{col}{pr}", fmt=INT)
        put(p, f"{col}{rel}", f"=IFERROR(INDEX($C{pr}:$N{pr},{j}+Components!$L${ci}),0)", BOLD, INT)
        put(p, f"{col}{val}", f"={col}{rel}*Components!$E${ci}", fmt=EUR0)
    for rr, fmt in ((g, INT), (s_, INT), (pr, INT), (rel, INT), (val, EUR0)):
        put(p, f"O{rr}", f"=SUM(C{rr}:N{rr})", BOLD, fmt)
    put(p, f"P{pr}", f"=SUMPRODUCT((COLUMN(C{pr}:N{pr})-2<=Components!$L${ci})*C{pr}:N{pr})", RED, INT)
    put(c, f"M{ci}", f"=AVERAGE('Purchase Plan'!C{g}:N{g})", GREEN, INT)
    REL_ROWS.append(rel); VAL_ROWS.append(val); END_ROWS.append((e, ci))
tot = 6 + len(comp) * BLK
put(p, f"A{tot}", "Total", BOLD, fill=TOTAL_FILL)
put(p, f"B{tot}", "Order value (EUR), all items", BOLD, fill=TOTAL_FILL)
put(p, f"A{tot + 1}", None, fill=TOTAL_FILL)
put(p, f"B{tot + 1}", "Stock value end of month (EUR)", BOLD, fill=TOTAL_FILL)
for j in range(1, 14):
    col = get_column_letter(2 + j)
    put(p, f"{col}{tot}", "=" + "+".join(f"{col}{v}" for v in VAL_ROWS), BOLD, EUR0, TOTAL_FILL)
    if j <= 12:
        put(p, f"{col}{tot + 1}", "=" + "+".join(f"{col}{e}*Components!$E${ci}" for e, ci in END_ROWS), BOLD, EUR0, TOTAL_FILL)
put(p, f"O{tot + 1}", f"=AVERAGE(C{tot + 1}:N{tot + 1})", BOLD, EUR0, TOTAL_FILL)
put(p, f"P{tot}", None, fill=TOTAL_FILL); put(p, f"P{tot + 1}", "← average", GREY, fill=TOTAL_FILL)
PAST_DUE = [6 + k * BLK + 4 for k in range(len(comp))]
p.freeze_panes = "C5"
bc = BarChart(); bc.type = "col"; bc.title = "Purchase orders to release per month (EUR)"
bc.add_data(Reference(p, min_col=3, max_col=14, min_row=tot), from_rows=True, titles_from_data=False)
bc.set_categories(Reference(p, min_col=3, max_col=14, min_row=4))
bc.series[0].graphicalProperties.solidFill = "1A4A9A"
bc.y_axis.numFmt = '€#,##0,"k"'; bc.y_axis.majorGridlines = None; bc.legend = None
bc.x_axis.delete = False; bc.y_axis.delete = False; bc.roundedCorners = False; bc.title.overlay = False
bc.height, bc.width = 8, 20
p.add_chart(bc, f"B{tot + 4}")

# =========================================================== Shortage Scenario
s = wb.create_sheet("Shortage Scenario")
setw(s, [62, 18, 18, 18, 18])
titles(s, "Scenario: 4K chipset shortage in the Q4 peak",
       "The chipset supplier confirms only part of the quantity for several months and lead time grows. What is the cheapest response?")
ci4 = C0 + comp.index[comp.item == "C-SOC-4K"][0]
put(s, "A4", "Situation", BOLD, border=False)
SIT = [
    ("Normal lead time (weeks)", f"=Components!F{ci4}", '0'),
    ("Lead time in shortage (weeks)", f"={A['lt_s']}", '0'),
    ("Allocation (share of quantity confirmed)", f"={A['alloc']}", PCT0),
    ("Allocation period: first month of 2021", f"={A['a_start']}", '0'),
    ("Allocation period: months", f"={A['a_len']}", '0'),
    ("4K demand in the allocation period (boxes)",
     f"=SUMPRODUCT((Forecast!$C${FC0}:$C${FC0 + 11}>=B8)*(Forecast!$C${FC0}:$C${FC0 + 11}<B8+B9)*Forecast!$E${FC0}:$E${FC0 + 11})", INT),
    ("Safety stock of 4K chipset already planned", f"=Components!O{ci4}", INT),
    ("Latest month to order for the allocation period (shortage lead time)",
     f'=IF(B8-ROUNDUP(B6/{A["wpm"]},0)<1,"Already late (before Jan 2021)",INDEX({{"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}},B8-ROUNDUP(B6/{A["wpm"]},0))&" 2021")', None),
    ("Chipset unit cost (EUR)", f"=Components!E{ci4}", EUR2),
]
for i, (lbl, f_, fmt) in enumerate(SIT, start=5):
    put(s, f"A{i}", lbl); put(s, f"B{i}", f_, GREEN if i != 12 else BOLD, fmt)
put(s, "A16", "Options", BOLD, border=False)
header(s, 17, ["Option", "Boxes short", "Lost margin", "Extra cost", "Total cost"])
OPT = [
    ("A. Do nothing (accept the allocation)",
     "=MAX(0,B10*(1-B7)-B11)", "=B18*{m}", "=0"),
    ("B. Pre-buy the gap",
     "=0", "=0", "=MAX(0,B10*(1-B7)-B11)*B13*{h}*{held}/12"),
    ("C. 30% to the second source",
     "=MAX(0,B10*(1-{sh})*(1-B7)-B11)", "=B20*{m}", "=B10*{sh}*B13*{pr}+{q}"),
    ("D. Second source + pre-buy the rest",
     "=0", "=0", "=B10*{sh}*B13*{pr}+{q}+MAX(0,B10*(1-{sh})*(1-B7)-B11)*B13*{h}*{held}/12"),
]
fmt_map = dict(m=A["m4k"], h=A["hold"], held=A["held"], sh=A["ss_share"], pr=A["ss_prem"], q=A["ss_qual"])
for i, (lbl, short, lost, extra) in enumerate(OPT, start=18):
    put(s, f"A{i}", lbl)
    put(s, f"B{i}", short.format(**fmt_map), fmt=INT)
    put(s, f"C{i}", lost.format(**fmt_map), fmt=EUR0)
    put(s, f"D{i}", extra.format(**fmt_map), fmt=EUR0)
    put(s, f"E{i}", f"=C{i}+D{i}", BOLD, EUR0)
put(s, "A23", "Cheapest option", BOLD, fill=TOTAL_FILL)
put(s, "B23", '=INDEX(A18:A21,MATCH(MIN(E18:E21),E18:E21,0))', BOLD, fill=TOTAL_FILL)
s.merge_cells("B23:E23")
put(s, "A24", "Saving vs doing nothing", BOLD, fill=TOTAL_FILL)
put(s, "B24", "=E18-MIN(E18:E21)", BOLD, EUR0, TOTAL_FILL)
put(s, "A26", "Why", BOLD, border=False)
put(s, "A27", "A lost 4K box costs its whole margin; holding an extra chipset for a few months costs only a fraction of its price. "
              "Pre-buying the gap is far cheaper than lost sales. The second source costs more per chip and needs qualification, "
              "but it also protects next year's supply — the decision is not only about this one peak.", NOTE, border=False, wrap=True)
s.merge_cells("A27:E30")

# =========================================================== Summary
m = wb.create_sheet("Summary", 0)
setw(m, [56, 20, 4, 60])
titles(m, "Demand & purchase planning 2021 — set-top boxes (HD and 4K)",
       "Synthetic data (NDA-safe), modelled on real electronics purchasing · Julia Mosina · 2026")
header(m, 4, ["Key number", "Value", "", "What it means"])
KP = [
    ("Forecast 2021, HD boxes", "=Forecast!D40", INT, "HD keeps declining"),
    ("Forecast 2021, 4K boxes", "=Forecast!E40", INT, "4K keeps growing"),
    ("Forecast 2021, total boxes", "=Forecast!F40", INT, ""),
    ("… growth vs 2020", "=Forecast!F41", PCT, ""),
    ("Forecast accuracy (backtest 2020, MAPE) — HD", f"={MAPE_HD}", PCT, "Model fitted on 2018–2019, compared with actual 2020"),
    ("Forecast accuracy (backtest 2020, MAPE) — 4K", f"={MAPE_4K}", PCT, ""),
    ("Purchase orders to release in 2021 (10 components)", f"='Purchase Plan'!O{tot}", EUR0, "Orders released Jan–Dec 2021; later receipts are ordered next year"),
    ("Average stock value at month end", f"='Purchase Plan'!O{tot + 1}", EUR0, "Working capital tied in components"),
    ("Components with past-due orders", f"=COUNTIF('Purchase Plan'!P{PAST_DUE[0]}:P{PAST_DUE[-1]},\">0\")", '0', "Receipts needed inside the lead time → expedite now"),
    ("Chipset shortage: cheapest response", "='Shortage Scenario'!B23", None, ""),
    ("… saving vs doing nothing", "='Shortage Scenario'!B24", EUR0, "Lost 4K margin avoided, net of extra cost"),
]
for i, (lbl, f_, fmt, note) in enumerate(KP, start=5):
    put(m, f"A{i}", lbl, BLACK if lbl.startswith("…") else BOLD)
    put(m, f"B{i}", f_, GREEN, fmt); put(m, f"D{i}", note, GREY)
r = 5 + len(KP) + 1
put(m, f"A{r}", "Recommendations", TITLE, border=False)
RECS = [
    "1. Plan 4K and HD separately: the mix shifts towards 4K every year, so shared parts and 4K parts grow while HD parts must not be over-ordered.",
    "2. Release chipset orders 4 months ahead and keep them on a rolling forecast with the supplier; they drive the whole plan.",
    "3. Expedite the past-due items now, or accept a few weeks of lower safety stock early in the year.",
    "4. If allocation is announced, pre-buy the 4K chipset gap and keep the second source warm — a lost box costs far more than a chip in stock.",
]
for j, txt in enumerate(RECS, start=r + 1):
    put(m, f"A{j}", txt, border=False, wrap=True); m.merge_cells(f"A{j}:D{j}"); m.row_dimensions[j].height = 30

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT)
print("saved", os.path.abspath(OUT))
