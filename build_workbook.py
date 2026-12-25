"""Builds hedge_fund_nav_pack.xlsx. Every result is an Excel formula; only inputs are typed.
The fund, investors, securities and broker statement are all fictional."""
import datetime as dt
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

D = dt.date
wb = Workbook()
wb.remove(wb.active)
HEAD, KEY = PatternFill("solid", fgColor="E7EAEE"), PatternFill("solid", fgColor="FFFF00")
THIN = Side(style="thin", color="999999")
MONEY, QTY, PRICE, PCT = "#,##0.00;(#,##0.00);-", "#,##0;(#,##0);-", "#,##0.0000;(#,##0.0000);-", "0.00%;(0.00%);-"
UNITS, DATE = "#,##0.0000;(#,##0.0000);-", "dd-mmm-yy"


def sheet(name, title, note, widths):
    ws = wb.create_sheet(name)
    ws["A1"], ws["A2"] = title, note
    ws["A1"].font, ws["A2"].font = Font(name="Arial", size=13, bold=True), Font(name="Arial", size=9, italic=True)
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def put(ws, ref, v, fmt=None, bold=False):
    c = ws[ref]
    c.value = v
    formula = isinstance(v, str) and v.startswith("=")
    number = isinstance(v, (int, float, D))
    color = "0000FF" if number else "008000" if formula and "!" in v else "000000"
    c.font = Font(name="Arial", size=10, bold=bold, color=color)
    if fmt:
        c.number_format = fmt
    elif isinstance(v, D):
        c.number_format = DATE
    return c


def head(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row, start + i, t)
        c.font, c.fill = Font(name="Arial", size=10, bold=True), HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.border = Border(bottom=THIN)


def total(ws, refs):
    for r in refs:
        ws[r].font = Font(name="Arial", size=10, bold=True)
        ws[r].border = Border(top=THIN)


for n in ("Summary",):
    S = sheet(n, "Alder Point Long/Short Fund: NAV pack, 30 November 2026",
              "Fictional fund built for practice. All amounts in USD.", [46, 20, 62])

# ---------------------------------------------------------------- Inputs
I = sheet("Inputs", "Fund terms and opening balances", "Blue = typed input. Black = formula. Green = link to another sheet.", [44, 20, 62])
head(I, 3, ["Item", "Value", "Note"])
inputs = [
    ("Version of the books", "Final", None, "Yellow switch: Final = after reconciliation fixes. Draft = before them."),
    ("Final = 1, Draft = 0", '=IF(B4="Final",1,0)', "0", "Used by the other sheets"),
    ("Previous NAV date", D(2026, 10, 31), DATE, ""),
    ("NAV date", D(2026, 11, 30), DATE, ""),
    ("Days in period", "=B7-B6", "0", ""),
    ("Management fee, a year", 0.02, PCT, "On NAV at the start of the month after subscriptions, actual/365"),
    ("Performance fee", 0.20, PCT, "On gains above the high-water mark"),
    ("Administration fee, a month", 6500, MONEY, "Fixed"),
    ("Stock borrow cost, a year", 0.01, PCT, "On opening short market value, 30/360"),
    ("Price tolerance", 0.02, PCT, "Vendor price against second source"),
    ("Opening cash", 5480000, MONEY, ""),
    ("Opening management fee payable", 25000, MONEY, "Paid in November"),
    ("Opening administration fee payable", 6500, MONEY, "Paid in November"),
    ("Opening performance fee payable", 182000, MONEY, "Charged at 31 October, paid in November"),
    ("Opening units", "=SUM(Investors!B5:B8)", UNITS, ""),
    ("Opening NAV", "=B14+SUM(Positions!R5:R12)+CorpActions!C21-B15-B16-B17", MONEY, "Cash + positions + accrued interest - payables"),
    ("Opening NAV per unit", "=B19/B18", PRICE, ""),
    ("High-water mark per unit", "=B20", PRICE, "Performance fee was charged at 31 October, so the mark resets to that NAV"),
]
for i, (a, v, f, note) in enumerate(inputs, 4):
    put(I, f"A{i}", a), put(I, f"B{i}", v, f), put(I, f"C{i}", note)
I["B4"].fill, I["B4"].font = KEY, Font(name="Arial", size=10, bold=True, color="0000FF")
dv = DataValidation(type="list", formula1='"Final,Draft"', allow_blank=False)
I.add_data_validation(dv), dv.add("B4")
FINAL = "Inputs!$B$5"

# ---------------------------------------------------------------- Pricing
P = sheet("Pricing", "Month-end prices and exceptions", "A vendor price outside tolerance is replaced by the second source after review.",
          [9, 24, 9, 10, 12, 12, 12, 11, 12, 12, 12, 12, 52])
head(P, 4, ["Ticker", "Security", "Type", "Multiplier", "31 Oct price", "Vendor 30 Nov", "Second source", "Difference",
            "Result", "Unchanged since Oct?", "Final price", "Price used", "Review note"])
secs = [
    ("BWE", "Brightwater Energy", "Equity", 1, 52.40, 55.90, 55.88, "Within tolerance"),
    ("CDF", "Calder Foods", "Equity", 1, 104.80, 53.10, 53.12, "Price halved: 2-for-1 split on 12 Nov, see CorpActions"),
    ("DMT", "Dunmore Tech", "Equity", 1, 88.10, 88.10, 91.60, "Vendor price is stale: same as October. Second source used"),
    ("EFB", "Eastfield Bank", "Equity", 1, 33.60, 34.70, 34.72, "Within tolerance"),
    ("FWM", "Fenwick Motors", "Equity", 1, 41.30, 38.90, 38.90, "Within tolerance"),
    ("GRR", "Glenrock Retail", "Equity", 1, 28.10, 28.95, 28.93, "Within tolerance"),
    ("HLP", "Harlow Pharma", "Equity", 1, 60.80, 64.40, 64.35, "Within tolerance"),
    ("TRN", "Tarn Utilities 6% 2030", "Bond", 0.01, 98.50, 98.90, 98.85, "Within tolerance. Clean price, % of face"),
]
for r, s in enumerate(secs, 5):
    for col, v in zip("ABCDEFG", s[:7]):
        put(P, f"{col}{r}", v, PRICE if col in "EFG" else None)
    put(P, f"H{r}", f"=F{r}/G{r}-1", PCT)
    put(P, f"I{r}", f'=IF(ABS(H{r})>Inputs!$B$13,"Exception","OK")')
    put(P, f"J{r}", f'=IF(F{r}=E{r},"Yes","No")')
    put(P, f"K{r}", f'=IF(I{r}="Exception",G{r},F{r})', PRICE)
    put(P, f"L{r}", f"=IF({FINAL}=1,K{r},F{r})", PRICE)
    put(P, f"M{r}", s[7])

# ---------------------------------------------------------------- Trades
T = sheet("Trades", "November trades", "Trade-date accounting, T+1 settlement. T006 was missing from the draft books and was found in the reconciliation.",
          [8, 11, 11, 9, 8, 10, 10, 13, 12, 9, 11, 15, 12, 15, 11, 10, 12, 15, 14, 11])
head(T, 4, ["Trade", "Trade date", "Settles", "Ticker", "Side", "Quantity", "Price", "Commission", "Entered", "In books?",
            "Signed quantity", "Cost (+) / proceeds (-)", "Commission booked", "Net cash", "Settled by NAV date?",
            "Opens position?", "Average cost", "Change in cost", "Realised gain", "Raw signed quantity"])
trades = [
    ("T001", D(2026, 11, 3), D(2026, 11, 4), "HLP", "Buy", 20000, 61.25, 200, "Draft"),
    ("T002", D(2026, 11, 5), D(2026, 11, 6), "BWE", "Sell", 15000, 54.10, 150, "Draft"),
    ("T003", D(2026, 11, 9), D(2026, 11, 10), "GRR", "Short", 10000, 27.60, 100, "Draft"),
    ("T004", D(2026, 11, 16), D(2026, 11, 17), "EFB", "Buy", 12000, 33.95, 120, "Draft"),
    ("T005", D(2026, 11, 18), D(2026, 11, 19), "FWM", "Cover", 15000, 39.80, 150, "Draft"),
    ("T006", D(2026, 11, 23), D(2026, 11, 24), "BWE", "Sell", 10000, 55.20, 100, "Recon fix"),
    ("T007", D(2026, 11, 24), D(2026, 11, 25), "HLP", "Buy", 8000, 63.10, 80, "Draft"),
    ("T008", D(2026, 11, 30), D(2026, 12, 1), "DMT", "Buy", 5000, 91.20, 50, "Draft"),
]
for r, t in enumerate(trades, 5):
    for col, v in zip("ABCDEFGHI", t):
        put(T, f"{col}{r}", v, {"F": QTY, "G": PRICE, "H": MONEY}.get(col))
    put(T, f"J{r}", f'=IF(I{r}="Draft",1,{FINAL})', "0")
    put(T, f"T{r}", f'=IF(OR(E{r}="Buy",E{r}="Cover"),1,-1)*F{r}', QTY)
    put(T, f"K{r}", f"=J{r}*T{r}", QTY)
    put(T, f"L{r}", f"=K{r}*G{r}", MONEY)
    put(T, f"M{r}", f"=J{r}*H{r}", MONEY)
    put(T, f"N{r}", f"=-L{r}-M{r}", MONEY)
    put(T, f"O{r}", f"=IF(C{r}<=Inputs!$B$7,1,0)", "0")
    put(T, f"P{r}", f'=IF(OR(E{r}="Buy",E{r}="Short"),1,0)', "0")
    put(T, f"Q{r}", f"=INDEX(Positions!$H$5:$H$12,MATCH(D{r},Positions!$A$5:$A$12,0))", PRICE)
    put(T, f"R{r}", f"=IF(P{r}=1,L{r},K{r}*Q{r})", MONEY)
    put(T, f"S{r}", f"=IF(P{r}=1,0,K{r}*Q{r}-L{r})", MONEY)

# ---------------------------------------------------------------- Corporate actions
C = sheet("CorpActions", "Corporate actions", "The draft books missed the split and used the wrong Brightwater dividend rate.",
          [34, 14, 16, 13, 13, 13, 14, 16, 16, 40])
head(C, 4, ["Split", "Ex-date", "New shares per old", "In books?"])
put(C, "A5", "CDF"), put(C, "B5", D(2026, 11, 12)), put(C, "C5", 2, "0"), put(C, "D5", f"={FINAL}", "0")
head(C, 8, ["Dividend", "Ex-date", "Pay date", "Draft rate", "Correct rate", "Rate used", "Shares at ex-date", "Amount", "Paid by NAV date?", "Note"])
divs = [("BWE", D(2026, 11, 10), D(2026, 11, 20), 0.50, 0.55, "Draft used last quarter's rate"),
        ("FWM", D(2026, 11, 13), D(2026, 11, 20), 0.20, 0.20, "Short position: the fund pays the dividend"),
        ("EFB", D(2026, 11, 27), D(2026, 12, 4), 0.30, 0.30, "Ex-date passed but not paid: book a receivable")]
for r, (tk, ex, pay, dr, cr, note) in enumerate(divs, 9):
    put(C, f"A{r}", tk), put(C, f"B{r}", ex), put(C, f"C{r}", pay), put(C, f"D{r}", dr, PRICE), put(C, f"E{r}", cr, PRICE)
    put(C, f"F{r}", f"=IF({FINAL}=1,E{r},D{r})", PRICE)
    put(C, f"G{r}", f'=INDEX(Positions!$B$5:$B$12,MATCH(A{r},Positions!$A$5:$A$12,0))+SUMIFS(Trades!$K$5:$K$12,Trades!$D$5:$D$12,A{r},Trades!$B$5:$B$12,"<"&B{r})', QTY)
    put(C, f"H{r}", f"=G{r}*F{r}", MONEY)
    put(C, f"I{r}", f"=IF(C{r}<=Inputs!$B$7,1,0)", "0"), put(C, f"J{r}", note)
head(C, 14, ["Bond coupon: TRN", "", "Value"])
for r, (a, v, f) in enumerate([
    ("Face value", "=Positions!B12", QTY), ("Coupon rate, a year", 0.06, PCT), ("Previous coupon date", D(2026, 5, 15), DATE),
    ("Coupon date in the month", D(2026, 11, 15), DATE), ("Paid on (next business day)", D(2026, 11, 16), DATE),
    ("Coupon received", "=C15*C16/2", MONEY), ("Accrued interest, opening (30/360)", "=C15*C16*DAYS360(C17,Inputs!B6)/360", MONEY),
    ("Accrued interest, closing (30/360)", "=C15*C16*DAYS360(C18,Inputs!B7)/360", MONEY),
    ("Interest income for November", "=C20-C21+C22", MONEY)], 15):
    put(C, f"A{r}", a), put(C, f"C{r}", v, f)

# ---------------------------------------------------------------- Positions
N = sheet("Positions", "Positions and gains", "Monthly weighted average cost. Shorts are negative. Commissions are expensed.",
          [9, 12, 12, 16, 12, 16, 12, 12, 12, 13, 16, 11, 16, 15, 15, 15, 15, 16])
head(N, 4, ["Ticker", "Opening quantity", "Opening unit cost", "Opening cost", "Opened", "Cost of opened", "Closed", "Average cost",
            "Split shares", "Closing quantity", "Closing cost", "Price", "Market value", "Unrealised, closing",
            "Unrealised, opening", "Change in unrealised", "Realised", "Opening market value"])
opening = [(60000, 48.20), (25000, 96.00), (30000, 79.50), (80000, 31.10), (-40000, 45.00), (-55000, 27.40), (0, 0), (2000000, 97.20)]
for r, (q, cost) in enumerate(opening, 5):
    m = f"Pricing!$D{r}"
    put(N, f"A{r}", f"=Pricing!A{r}"), put(N, f"B{r}", q, QTY), put(N, f"C{r}", cost, PRICE)
    put(N, f"D{r}", f"=B{r}*C{r}*{m}", MONEY)
    for col, src, flag in (("E", "K", 1), ("F", "L", 1), ("G", "K", 0)):
        put(N, f"{col}{r}", f"=SUMIFS(Trades!${src}$5:${src}$12,Trades!$D$5:$D$12,$A{r},Trades!$P$5:$P$12,{flag})", MONEY if col == "F" else QTY)
    put(N, f"H{r}", f"=IF(B{r}+E{r}=0,0,(D{r}+F{r})/(B{r}+E{r}))", PRICE)
    put(N, f"I{r}", f"=IF(A{r}=CorpActions!$A$5,(B{r}+E{r}+G{r})*(CorpActions!$C$5-1)*CorpActions!$D$5,0)", QTY)
    put(N, f"J{r}", f"=B{r}+E{r}+G{r}+I{r}", QTY)
    put(N, f"K{r}", f"=D{r}+F{r}+G{r}*H{r}", MONEY)
    put(N, f"L{r}", f"=Pricing!L{r}", PRICE)
    put(N, f"M{r}", f"=J{r}*L{r}*{m}", MONEY)
    put(N, f"N{r}", f"=M{r}-K{r}", MONEY)
    put(N, f"R{r}", f"=B{r}*Pricing!E{r}*{m}", MONEY)
    put(N, f"O{r}", f"=R{r}-D{r}", MONEY)
    put(N, f"P{r}", f"=N{r}-O{r}", MONEY)
    put(N, f"Q{r}", f"=SUMIFS(Trades!$S$5:$S$12,Trades!$D$5:$D$12,$A{r})", MONEY)
put(N, "A13", "Total")
for col in "DFKMNOPQR":
    put(N, f"{col}13", f"=SUM({col}5:{col}12)", MONEY)
total(N, [f"{c}13" for c in "ABCDEFGHIJKLMNOPQR"])

# ---------------------------------------------------------------- OTC
O = sheet("OTC", "OTC total return swap", "The fund receives the return on Ivory Shipping and pays financing. Checked to the counterparty statement.", [40, 20, 20, 20])
head(O, 4, ["Term", "Fund books", "Counterparty", "Difference"])
for r, (a, v, f) in enumerate([
    ("Trade date", D(2026, 11, 2), DATE), ("Shares", 50000, QTY), ("Start price", 42.00, PRICE), ("30 Nov price", 43.10, PRICE),
    ("Financing rate, actual/360", 0.06, PCT), ("Notional", "=B6*B7", MONEY), ("Days", "=Inputs!B7-B5", "0"),
    ("Price gain", "=B6*(B8-B7)", MONEY), ("Financing owed", "=ROUND(B10*B9*B11/360,2)", MONEY), ("Net value to the fund", "=B12-B13", MONEY)], 5):
    put(O, f"A{r}", a), put(O, f"B{r}", v, f)
for r, v in ((6, 50000), (10, 2100000), (12, 55000), (13, 9800), (14, 45200)):
    put(O, f"C{r}", v, MONEY), put(O, f"D{r}", f"=B{r}-C{r}", MONEY)

# ---------------------------------------------------------------- Accruals
A = sheet("Accruals", "Fees and accruals", "Performance fee is worked out last, on NAV after every other cost.", [48, 20, 20, 20, 20])
head(A, 4, ["Payable", "Opening", "Paid", "Charge for November", "Closing"])
for r, (a, o, ch) in enumerate([
    ("Management fee", "=Inputs!B15", "=ROUND((Inputs!B19+Investors!C9)*Inputs!B9*Inputs!B8/365,2)"),
    ("Administration fee", "=Inputs!B16", "=Inputs!B11"), ("Performance fee", "=Inputs!B17", "=B27"),
    ("Stock borrow cost", 0, "=ROUND(-SUMIF(Positions!R5:R12,\"<0\")*Inputs!B12*30/360,2)")], 5):
    put(A, f"A{r}", a), put(A, f"B{r}", o, MONEY), put(A, f"C{r}", f"=B{r}", MONEY), put(A, f"D{r}", ch, MONEY)
    put(A, f"E{r}", f"=B{r}-C{r}+D{r}", MONEY)
head(A, 11, ["Performance fee", "Amount"])
for r, (a, v, f) in enumerate([
    ("Positions at market value", "=Positions!M13", MONEY), ("Cash", "=Cash!D21", MONEY),
    ("Dividend receivable", "=SUMIFS(CorpActions!H9:H11,CorpActions!I9:I11,0)", MONEY), ("Accrued bond interest", "=CorpActions!C22", MONEY),
    ("Swap value", "=OTC!B14", MONEY), ("Payable for unsettled trades", "=SUMIFS(Trades!N5:N12,Trades!O5:O12,0)", MONEY),
    ("Management fee payable", "=-E5", MONEY), ("Administration fee payable", "=-E6", MONEY), ("Stock borrow payable", "=-E8", MONEY),
    ("NAV before performance fee", "=SUM(B12:B20)", MONEY), ("Units", "=Investors!E9", UNITS),
    ("NAV per unit before performance fee", "=B21/B22", PRICE), ("High-water mark", "=Inputs!B21", PRICE),
    ("Gain above the mark, per unit", "=MAX(0,B23-B24)", PRICE), ("Fee rate", "=Inputs!B10", PCT),
    ("Performance fee", "=ROUND(B25*B22*B26,2)", MONEY)], 12):
    put(A, f"A{r}", a), put(A, f"B{r}", v, f)
total(A, ["A21", "B21", "A27", "B27"])

# ---------------------------------------------------------------- Cash
K = sheet("Cash", "Cash ledger", "Settled cash only. Column E shows the draft books, whichever version is switched on.", [10, 13, 44, 18, 18])
head(K, 4, ["Reference", "Date", "Description", "Books", "Draft books"])
cash = [("OPEN", D(2026, 10, 31), "Opening balance", "=Inputs!B14", None), ("SUB", D(2026, 11, 2), "Subscription, Investor D", "=Investors!C9", None),
        ("MGMT", D(2026, 11, 6), "October management fee paid", "=-Accruals!C5", None), ("ADMIN", D(2026, 11, 6), "October administration fee paid", "=-Accruals!C6", None),
        ("PERF", D(2026, 11, 6), "October performance fee paid", "=-Accruals!C7", None)]
for i, t in enumerate(trades, 5):
    cash.append((t[0], t[2], f"{t[4]} {t[5]:,} {t[3]}", f"=Trades!N{i}*Trades!O{i}",
                 f'=IF(Trades!I{i}="Draft",(-Trades!T{i}*Trades!G{i}-Trades!H{i})*Trades!O{i},0)'))
cash += [("DIV-BWE", D(2026, 11, 20), "Brightwater dividend", "=CorpActions!H9*CorpActions!I9", "=CorpActions!G9*CorpActions!D9*CorpActions!I9"),
         ("DIV-FWM", D(2026, 11, 20), "Fenwick dividend paid on short", "=CorpActions!H10*CorpActions!I10", None),
         ("CPN-TRN", D(2026, 11, 16), "Tarn bond coupon", "=CorpActions!C20", None)]
for r, (ref, d, desc, f, dr) in enumerate(cash, 5):
    put(K, f"A{r}", ref), put(K, f"B{r}", d), put(K, f"C{r}", desc), put(K, f"D{r}", f, MONEY), put(K, f"E{r}", dr or f"=D{r}", MONEY)
assert len(cash) == 16
put(K, "C21", "Closing cash"), put(K, "D21", "=SUM(D5:D20)", MONEY), put(K, "E21", "=SUM(E5:E20)", MONEY)
total(K, ["C21", "D21", "E21"])

# ---------------------------------------------------------------- Broker
B = sheet("Broker", "Prime broker statement, 30 November 2026", "Typed in as received. The broker reports settled positions.", [12, 16, 14, 18, 4, 12, 40, 18])
head(B, 4, ["Ticker", "Quantity", "Price", "Market value"])
broker_pos = [("BWE", 35000, 55.90), ("CDF", 50000, 53.10), ("DMT", 30000, 91.60), ("EFB", 92000, 34.70),
              ("FWM", -25000, 38.90), ("GRR", -65000, 28.95), ("HLP", 28000, 64.40), ("TRN", 2000000, 98.90)]
for r, (tk, q, p) in enumerate(broker_pos, 5):
    put(B, f"A{r}", tk), put(B, f"B{r}", q, QTY), put(B, f"C{r}", p, PRICE), put(B, f"D{r}", f"=B{r}*C{r}*Pricing!D{r}", MONEY)
head(B, 4, ["Reference", "Description", "Amount"], 6)
broker_cash = [("OPEN", "Opening balance", 5480000), ("SUB", "Wire in", 1000000), ("MGMT", "Wire out", -25000), ("ADMIN", "Wire out", -6500),
               ("PERF", "Wire out", -182000), ("T001", "Purchase", -1225200), ("T002", "Sale", 811350), ("T003", "Short sale", 275900),
               ("T004", "Purchase", -407520), ("T005", "Cover", -597150), ("T006", "Sale", 551900), ("T007", "Purchase", -504880),
               ("DIV-BWE", "Dividend", 24750), ("DIV-FWM", "Dividend charged on short", -8000), ("CPN-TRN", "Coupon", 60000),
               ("WIRE-X", "Wire fee", -1250)]
for r, (ref, desc, amt) in enumerate(broker_cash, 5):
    put(B, f"F{r}", ref), put(B, f"G{r}", desc), put(B, f"H{r}", amt, MONEY)
put(B, "G21", "Closing cash"), put(B, "H21", "=SUM(H5:H20)", MONEY), total(B, ["G21", "H21"])

# ---------------------------------------------------------------- Recon
R = sheet("Recon", "Reconciliation to the prime broker", "Draft break = what was found. Unexplained = what is left in the version switched on.",
          [11, 16, 16, 16, 16, 16, 16, 16, 66])
head(R, 4, ["Positions", "Draft books", "Broker", "Draft break", "Books now", "Not settled yet", "Unexplained", "", "Cause and action"])
pos_note = {"BWE": "Sale T006 was never booked. Book the trade.", "CDF": "2-for-1 split missed. Book 25,000 new shares.",
            "DMT": "Timing: T008 was bought on 30 Nov and settles on 1 Dec. No change."}
for r, s in enumerate(secs, 5):
    put(R, f"A{r}", s[0])
    put(R, f"B{r}", f'=Positions!B{r}+SUMIFS(Trades!$T$5:$T$12,Trades!$D$5:$D$12,A{r},Trades!$I$5:$I$12,"Draft")', QTY)
    put(R, f"C{r}", f"=Broker!B{r}", QTY), put(R, f"D{r}", f"=B{r}-C{r}", QTY), put(R, f"E{r}", f"=Positions!J{r}", QTY)
    put(R, f"F{r}", f"=SUMIFS(Trades!$K$5:$K$12,Trades!$D$5:$D$12,A{r},Trades!$O$5:$O$12,0)", QTY)
    put(R, f"G{r}", f"=E{r}-F{r}-C{r}", QTY), put(R, f"I{r}", pos_note.get(s[0], "Agrees"))
head(R, 15, ["Cash", "Draft books", "Broker", "Draft break", "Books now", "Broker error", "Unexplained", "", "Cause and action"])
cash_note = {"T006": "Same missing sale as the position break. Book the trade.",
             "DIV-BWE": "Booked at 0.50, correct rate is 0.55. Correct the dividend.",
             "WIRE-X": "Broker charged a fee the fund does not owe. Ask the broker to reverse it. Books unchanged."}
for r, ref in enumerate([c[0] for c in cash] + ["WIRE-X"], 16):
    put(R, f"A{r}", ref)
    put(R, f"B{r}", f"=SUMIFS(Cash!$E$5:$E$20,Cash!$A$5:$A$20,A{r})", MONEY)
    put(R, f"C{r}", f"=SUMIFS(Broker!$H$5:$H$20,Broker!$F$5:$F$20,A{r})", MONEY)
    put(R, f"D{r}", f"=B{r}-C{r}", MONEY)
    put(R, f"E{r}", f"=SUMIFS(Cash!$D$5:$D$20,Cash!$A$5:$A$20,A{r})", MONEY)
    put(R, f"F{r}", -1250 if ref == "WIRE-X" else 0, MONEY)
    put(R, f"G{r}", f"=E{r}+F{r}-C{r}", MONEY)
    put(R, f"I{r}", cash_note.get(ref, "Not settled until 1 Dec: nothing in cash yet" if ref == "T008" else "Agrees"))
put(R, "A33", "Total")
for col in "BCDEFG":
    put(R, f"{col}33", f"=SUM({col}16:{col}32)", MONEY)
total(R, [f"{c}33" for c in "ABCDEFG"])
head(R, 36, ["Value", "Books now", "Not settled yet", "Broker", "Unexplained", "", "", "", "Note"])
for r, s in enumerate(secs, 37):
    k = r - 32
    put(R, f"A{r}", s[0]), put(R, f"B{r}", f"=Positions!M{k}", MONEY), put(R, f"C{r}", f"=F{k}*Pricing!L{k}*Pricing!D{k}", MONEY)
    put(R, f"D{r}", f"=Broker!D{k}", MONEY), put(R, f"E{r}", f"=B{r}-C{r}-D{r}", MONEY)
    put(R, f"I{r}", "Draft used a stale vendor price. See Pricing." if s[0] == "DMT" else "")

# ---------------------------------------------------------------- Trial balance accounts
accounts = [(1000, "Cash", "Asset", "=Inputs!B14"), (1100, "Investments at cost", "Asset", "=Positions!D13"),
            (1150, "Unrealised gain on investments", "Asset", "=Positions!O13"), (1200, "Dividends receivable", "Asset", 0),
            (1210, "Accrued interest receivable", "Asset", "=CorpActions!C21"), (1300, "Swap value", "Asset", 0),
            (2000, "Payable for unsettled trades", "Liability", 0), (2100, "Management fee payable", "Liability", "=-Accruals!B5"),
            (2110, "Administration fee payable", "Liability", "=-Accruals!B6"), (2120, "Performance fee payable", "Liability", "=-Accruals!B7"),
            (2130, "Stock borrow payable", "Liability", 0), (2140, "Redemptions payable", "Liability", 0),
            (3000, "Investor capital", "Capital", "=-Inputs!B19"),
            (4000, "Realised gain on investments", "Income", 0), (4010, "Change in unrealised gain", "Income", 0),
            (4020, "Dividend income", "Income", 0), (4030, "Bond interest income", "Income", 0), (4040, "Swap price gain", "Income", 0),
            (5000, "Commissions", "Expense", 0), (5010, "Dividends paid on shorts", "Expense", 0), (5020, "Swap financing", "Expense", 0),
            (5030, "Stock borrow cost", "Expense", 0), (5040, "Management fee", "Expense", 0), (5050, "Administration fee", "Expense", 0),
            (5060, "Performance fee", "Expense", 0)]
last = 4 + len(accounts)

# ---------------------------------------------------------------- Journals
J = sheet("Journals", "Journal entries", "Each entry balances: see the table on the right.", [9, 12, 44, 10, 32, 17, 17, 17, 4, 10, 16])
head(J, 4, ["Entry", "Date", "Description", "Account", "Account name", "Amount (+ debit)", "Debit", "Credit"])
nav, je = D(2026, 11, 30), []


def entry(date, desc, lines):
    no = f"J{len({e[0] for e in je}) + 1:02d}"
    je.extend((no, date, desc, a, f) for a, f in lines)


entry(D(2026, 11, 2), "Subscription, Investor D", [(1000, "=Investors!C9"), (3000, "=-Investors!C9")])
entry(D(2026, 11, 6), "Pay October fees", [(2100, "=Accruals!C5"), (2110, "=Accruals!C6"), (2120, "=Accruals!C7"), (1000, "=-SUM(Accruals!C5:C7)")])
for i, t in enumerate(trades, 5):
    gain = [(4000, f"=-Trades!S{i}")] if t[4] in ("Sell", "Cover") else []
    entry(t[1], f"{t[0]} {t[4]} {t[5]:,} {t[3]}", [(1100, f"=Trades!R{i}"), (5000, f"=Trades!M{i}")] + gain
          + [(2000 if t[2] > nav else 1000, f"=Trades!N{i}")])
entry(D(2026, 11, 20), "Brightwater dividend", [(1000, "=CorpActions!H9"), (4020, "=-CorpActions!H9")])
entry(D(2026, 11, 20), "Fenwick dividend on short", [(5010, "=-CorpActions!H10"), (1000, "=CorpActions!H10")])
entry(D(2026, 11, 27), "Eastfield dividend, not yet paid", [(1200, "=CorpActions!H11"), (4020, "=-CorpActions!H11")])
entry(D(2026, 11, 16), "Tarn coupon received", [(1000, "=CorpActions!C20"), (1210, "=-CorpActions!C21"), (4030, "=CorpActions!C21-CorpActions!C20")])
entry(nav, "Bond interest accrued since coupon", [(1210, "=CorpActions!C22"), (4030, "=-CorpActions!C22")])
entry(nav, "Mark positions to market", [(1150, "=Positions!P13"), (4010, "=-Positions!P13")])
entry(nav, "Swap value and financing", [(1300, "=OTC!B14"), (5020, "=OTC!B13"), (4040, "=-OTC!B12")])
entry(nav, "Management fee", [(5040, "=Accruals!D5"), (2100, "=-Accruals!D5")])
entry(nav, "Administration fee", [(5050, "=Accruals!D6"), (2110, "=-Accruals!D6")])
entry(nav, "Stock borrow cost", [(5030, "=Accruals!D8"), (2130, "=-Accruals!D8")])
entry(nav, "Performance fee", [(5060, "=Accruals!D7"), (2120, "=-Accruals!D7")])
entry(nav, "Redemption, Investor B", [(3000, "=Investors!L9"), (2140, "=-Investors!L9")])
jl = 4 + len(je)
for r, (no, date, desc, acct, f) in enumerate(je, 5):
    put(J, f"A{r}", no), put(J, f"B{r}", date), put(J, f"C{r}", desc)
    put(J, f"D{r}", acct, "0"), put(J, f"E{r}", f"=INDEX(TrialBalance!$B$5:$B${last},MATCH(D{r},TrialBalance!$A$5:$A${last},0))")
    put(J, f"F{r}", f, MONEY), put(J, f"G{r}", f"=MAX(F{r},0)", MONEY), put(J, f"H{r}", f"=MAX(-F{r},0)", MONEY)
put(J, f"E{jl + 1}", "Total"), put(J, f"G{jl + 1}", f"=SUM(G5:G{jl})", MONEY), put(J, f"H{jl + 1}", f"=SUM(H5:H{jl})", MONEY)
total(J, [f"{c}{jl + 1}" for c in "EFGH"])
nos = sorted({e[0] for e in je})
head(J, 4, ["Entry", "Difference"], 10)
for r, no in enumerate(nos, 5):
    put(J, f"J{r}", no), put(J, f"K{r}", f"=ROUND(SUMIFS($F$5:$F${jl},$A$5:$A${jl},J{r}),2)", MONEY)
jn = 4 + len(nos)

# ---------------------------------------------------------------- Trial balance
TB = sheet("TrialBalance", "Trial balance", "Debits are positive and credits are negative, so the total must be zero.", [10, 34, 12, 20, 20, 20])
head(TB, 4, ["Account", "Name", "Type", "Opening", "November entries", "Closing"])
for r, (no, name, typ, o) in enumerate(accounts, 5):
    put(TB, f"A{r}", no, "0"), put(TB, f"B{r}", name), put(TB, f"C{r}", typ), put(TB, f"D{r}", o, MONEY)
    put(TB, f"E{r}", f"=SUMIFS(Journals!$F$5:$F${jl},Journals!$D$5:$D${jl},A{r})", MONEY), put(TB, f"F{r}", f"=D{r}+E{r}", MONEY)
put(TB, f"B{last + 1}", "Total")
for col in "DEF":
    put(TB, f"{col}{last + 1}", f"=ROUND(SUM({col}5:{col}{last}),2)", MONEY)
total(TB, [f"{c}{last + 1}" for c in "ABCDEF"])
row = {no: r for r, (no, *_) in enumerate(accounts, 5)}
tb = lambda typ: f'SUMIFS(TrialBalance!F5:F{last},TrialBalance!C5:C{last},"{typ}")'

# ---------------------------------------------------------------- Financials
F = sheet("Financials", "Financial statements, November 2026", "Unaudited practice statements taken from the trial balance.", [48, 22])
r = 4
head(F, r, ["Statement of assets and liabilities", "30 Nov 2026"])
rows = {}


def line(label, f, bold=False):
    global r
    r += 1
    put(F, f"A{r}", label), put(F, f"B{r}", f, MONEY)
    if bold:
        total(F, [f"A{r}", f"B{r}"])
    return r


a0 = r + 1
line("Long positions at market value", '=SUMIF(Positions!M5:M12,">0")'), line("Short positions at market value", '=SUMIF(Positions!M5:M12,"<0")')
for no in (1000, 1200, 1210, 1300):
    line(accounts[row[no] - 5][1], f"=TrialBalance!F{row[no]}")
ra = line("Total assets net of shorts", f"=SUM(B{a0}:B{r})", True)
l0 = r + 1
for no in (2000, 2100, 2110, 2120, 2130, 2140):
    line(accounts[row[no] - 5][1], f"=-TrialBalance!F{row[no]}")
rl = line("Total liabilities", f"=SUM(B{l0}:B{r})", True)
rn = line("Net assets", f"=B{ra}-B{rl}", True)
r += 2
head(F, r, ["Income statement", "November 2026"])
i0 = r + 1
for no, name, typ, _ in accounts:
    if typ in ("Income", "Expense"):
        line(name, f"=-TrialBalance!F{row[no]}")
ri = line("Net income", f"=SUM(B{i0}:B{r})", True)
r += 2
head(F, r, ["Movement in net assets", "November 2026"])
m0 = r + 1
line("Opening net assets", "=Inputs!B19"), line("Subscriptions", "=Investors!C9"), line("Net income", f"=B{ri}"), line("Redemptions", "=-Investors!L9")
rm = line("Closing net assets", f"=SUM(B{m0}:B{r})", True)

# ---------------------------------------------------------------- Investors
V = sheet("Investors", "Investor allocation", "Subscription at the 31 October NAV per unit. Redemption at the 30 November NAV per unit. One class of units.",
          [14, 14, 16, 14, 14, 11, 18, 17, 18, 13, 13, 17, 14, 18, 11])
head(V, 4, ["Investor", "Opening units", "Subscription", "Units issued", "Units in November", "Share", "Opening value + subscription", "Net income share",
            "Value before redemption", "Return", "Units redeemed", "Redemption", "Closing units", "Closing value", "Closing share"])
for r2, (nm, u, sub, red) in enumerate([("Investor A", 6000, 0, 0), ("Investor B", 4500, 0, 1500), ("Investor C", 3500, 0, 0), ("Investor D", 0, 1000000, 0)], 5):
    put(V, f"A{r2}", nm), put(V, f"B{r2}", u, UNITS), put(V, f"C{r2}", sub, MONEY)
    put(V, f"D{r2}", f"=ROUND(C{r2}/Inputs!$B$20,4)", UNITS), put(V, f"E{r2}", f"=B{r2}+D{r2}", UNITS), put(V, f"F{r2}", f"=E{r2}/E$9", PCT)
    put(V, f"G{r2}", f"=B{r2}*Inputs!$B$20+C{r2}", MONEY), put(V, f"H{r2}", f"=I{r2}-G{r2}", MONEY)
    put(V, f"I{r2}", f"=E{r2}*Summary!$B$9", MONEY), put(V, f"J{r2}", f"=I{r2}/G{r2}-1", PCT)
    put(V, f"K{r2}", red, UNITS), put(V, f"L{r2}", f"=ROUND(K{r2}*Summary!$B$9,2)", MONEY)
    put(V, f"M{r2}", f"=E{r2}-K{r2}", UNITS), put(V, f"N{r2}", f"=I{r2}-L{r2}", MONEY), put(V, f"O{r2}", f"=N{r2}/N$9", PCT)
put(V, "A9", "Total")
for col in "BCDEFGHIKLMNO":
    put(V, f"{col}9", f"=SUM({col}5:{col}8)", V[f"{col}5"].number_format)
total(V, [f"{c}9" for c in "ABCDEFGHIJKLMNO"])

# ---------------------------------------------------------------- Checks
X = sheet("Checks", "Control checks", "The Draft version fails the reconciliation and pricing checks. The Final version must pass all of them.", [64, 20, 12])
head(X, 4, ["Check", "Difference", "Result"])
checks = [
    ("Every journal entry balances", f"=SUMPRODUCT(ABS(Journals!K5:K{jn}))"),
    ("Trial balance adds to zero", f"=TrialBalance!F{last + 1}"),
    ("NAV from positions = NAV from the trial balance", f"=(Accruals!B21-Accruals!B27-Investors!L9)-Financials!B{rn}"),
    ("Movement in net assets = net assets", f"=Financials!B{rm}-Financials!B{rn}"),
    ("Investor values add to net assets", f"=Investors!N9-Financials!B{rn}"),
    ("Investor income shares add to net income", f"=Investors!H9-Financials!B{ri}"),
    ("Cash ledger = cash in the trial balance", f"=Cash!D21-TrialBalance!F{row[1000]}"),
    ("Position cost = cost in the trial balance", f"=Positions!K13-TrialBalance!F{row[1100]}"),
    ("Unrealised gain = trial balance", f"=Positions!N13-TrialBalance!F{row[1150]}"),
    ("No unexplained position breaks", "=SUMPRODUCT(ABS(Recon!G5:G12))"),
    ("No unexplained cash breaks", "=SUMPRODUCT(ABS(Recon!G16:G32))"),
    ("No unexplained value differences", "=SUMPRODUCT(ABS(Recon!E37:E44))"),
    ("Every price used is within tolerance of the second source", "=SUMPRODUCT(--(ABS(Pricing!L5:L12/Pricing!G5:G12-1)>Inputs!B13))"),
    ("Swap agrees to the counterparty", "=ABS(OTC!D6)+ABS(OTC!D12)+ABS(OTC!D13)+ABS(OTC!D14)"),
]
for r3, (a, f) in enumerate(checks, 5):
    put(X, f"A{r3}", a), put(X, f"B{r3}", f, "#,##0.00;(#,##0.00);0.00"), put(X, f"C{r3}", f'=IF(ABS(B{r3})<0.05,"PASS","FAIL")')
xl = 4 + len(checks)
put(X, f"A{xl + 1}", "Checks passed"), put(X, f"C{xl + 1}", f'=COUNTIF(C5:C{xl},"PASS")&" of {len(checks)}"'), total(X, [f"{c}{xl + 1}" for c in "ABC"])
X.conditional_formatting.add(f"C5:C{xl}", CellIsRule(operator="equal", formula=['"FAIL"'], font=Font(color="C00000", bold=True)))

# ---------------------------------------------------------------- Summary
head(S, 4, ["Result", "Amount"])
for r4, (a, v, f) in enumerate([
    ("Version of the books", "=Inputs!B4", None), ("NAV before performance fee", "=Accruals!B21", MONEY), ("NAV before redemptions", "=B6-Accruals!B27", MONEY),
    ("Units", "=Accruals!B22", UNITS), ("NAV per unit", "=B7/B8", PRICE), ("Opening NAV per unit", "=Inputs!B20", PRICE), ("Return for November", "=B9/B10-1", PCT),
    ("Redemptions", "=-Investors!L9", MONEY), ("Closing net assets", "=B7+B12", MONEY), ("Closing units", "=Investors!M9", UNITS),
    ("Control checks passed", f"=Checks!C{xl + 1}", None)], 5):
    put(S, f"A{r4}", a), put(S, f"B{r4}", v, f)
    S[f"B{r4}"].alignment = Alignment(horizontal="right")
for ref in ("A9", "B9", "A13", "B13"):
    S[ref].font = Font(name="Arial", size=10, bold=True)
head(S, 18, ["What the reconciliation changed", "Effect on NAV", "How it was found"])
only = lambda x: f'=IF({FINAL}=1,{x},0)'
fixes = [("Sale T006 booked (10,000 BWE)", "Trades!F10*(Trades!G10-Positions!L5)-Trades!H10", "Position and cash break"),
         ("2-for-1 split booked (25,000 CDF)", "Positions!I6*Positions!L6", "Position break"),
         ("BWE dividend at 0.55, not 0.50", "CorpActions!G9*(CorpActions!E9-CorpActions!D9)", "Cash break"),
         ("DMT stale price replaced", "Positions!J7*(Pricing!K7-Pricing!F7)", "Price check and value difference")]
for r5, (a, f, how) in enumerate(fixes, 19):
    put(S, f"A{r5}", a), put(S, f"B{r5}", only(f), MONEY), put(S, f"C{r5}", how)
put(S, "A23", "Performance fee on those changes")
put(S, "B23", only("-(Accruals!B27-ROUND(MAX(0,(Accruals!B21-SUM(B19:B22))/Accruals!B22-Accruals!B24)*Accruals!B22*Accruals!B26,2))"), MONEY)
put(S, "A24", "Total change in NAV"), put(S, "B24", "=SUM(B19:B23)", MONEY)
put(S, "A25", "NAV per unit before the fixes"), put(S, "B25", "=(B7-B24)/B8", PRICE)
total(S, ["A24", "B24"])
put(S, "A27", "Still open with the broker"), put(S, "B27", "=Recon!F32", MONEY), put(S, "C27", "Wire fee charged in error. No effect on NAV: the fund does not owe it.")
wb.move_sheet("Investors", -1)
for ws in wb:
    ws.freeze_panes = "B5"
    for rw in ws.iter_rows(min_row=4):
        for c in rw:
            if c.fill == HEAD and c.value:
                below = ws.cell(c.row + 1, c.column)
                c.alignment = Alignment(wrap_text=True, vertical="center", indent=0 if below.number_format != "General" else 1,
                                        horizontal="right" if below.number_format != "General" else "left")
            elif c.value is not None and c.number_format == "General" and c.alignment.horizontal != "right":
                c.alignment = Alignment(horizontal="left", indent=1)
S["B4"].alignment = Alignment(horizontal="right")
out = sys.argv[1] if len(sys.argv) > 1 else "hedge_fund_nav_pack.xlsx"
if len(sys.argv) > 2:
    I["B4"].value = sys.argv[2]
wb.save(out)
print(out, sum(isinstance(c.value, str) and c.value.startswith("=") for ws in wb for rw in ws.iter_rows() for c in rw), "formulas,", len(wb.sheetnames), "sheets,", len(nos), "entries")
