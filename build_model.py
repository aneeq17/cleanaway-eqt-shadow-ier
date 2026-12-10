"""Cleanaway (ASX:CWY) shadow independent expert valuation model.
Builds a formula-driven Excel workbook. All $ figures A$m unless stated."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference, Series

F = "Arial"
BLUE = Font(name=F, color="0000FF", size=10)
BLACK = Font(name=F, color="000000", size=10)
GREEN = Font(name=F, color="008000", size=10)
BOLD = Font(name=F, bold=True, size=10)
HEAD = Font(name=F, bold=True, size=10, color="FFFFFF")
TITLE = Font(name=F, bold=True, size=14, color="1F3864")
SUB = Font(name=F, italic=True, size=9, color="595959")
NAVY = PatternFill("solid", fgColor="1F3864")
LIGHT = PatternFill("solid", fgColor="DDEBF7")
YEL = PatternFill("solid", fgColor="FFFF00")
THIN = Side(style="thin", color="A6A6A6")
TOP = Border(top=THIN)

M = '#,##0.0;(#,##0.0);"-"'
M0 = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
X = '0.0"x"'
PS = '$0.000'
PS2 = '$0.00'

wb = Workbook()

def sheet(name, title, subtitle, widths):
    ws = wb.create_sheet(name)
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = subtitle; ws["A2"].font = SUB
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[L(i)].width = w
    ws.sheet_view.showGridLines = False
    return ws

def hdr(ws, row, labels, start=1):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=t)
        c.font = HEAD; c.fill = NAVY
        c.alignment = Alignment(horizontal="center" if i else "left", wrap_text=True)

def put(ws, ref, val, fmt=None, font=None, note=None, fill=None):
    c = ws[ref]; c.value = val
    if fmt: c.number_format = fmt
    if font is None:
        font = BLACK if (isinstance(val, str) and val.startswith("=")) else (BLUE if isinstance(val, (int, float)) else BLACK)
    c.font = font
    if note: c.comment = Comment(note, "Model")
    if fill: c.fill = fill
    return c

# ------------------------------------------------------------------ Inputs
wb.remove(wb.active)
cov = sheet("Cover", "Cleanaway Waste Management (ASX:CWY): shadow independent expert valuation",
            "Prepared by Aneeq Mohamed. A$m unless stated. Valuation of 100% of Cleanaway on a control basis, tested against EQT's A$3.095 per share scheme.",
            [34, 16, 16, 60])

inp = sheet("Inputs", "Inputs and assumptions", "Blue = hardcoded input (source in column D). Yellow = key judgement. Black = formula.", [44, 14, 12, 90])
hdr(inp, 4, ["Item", "Value", "Unit", "Source / rationale"])
rows = [
    ("Transaction and market", None, None, None),
    ("Scheme consideration per share", 3.095, "A$", "Scheme Implementation Deed, 19 Oct 2026: A$3.13 indicative less 3.5c FY26 final dividend (Rask Media / EQT release)"),
    ("Undisturbed share price (12 Aug 2026)", 2.37, "A$", "Cleanaway ASX release 13 Aug 2026 (EQT proposal)"),
    ("1-month VWAP to 12 Aug 2026", 2.33, "A$", "Cleanaway ASX release 13 Aug 2026"),
    ("6-month VWAP to 12 Aug 2026", 2.34, "A$", "Cleanaway ASX release 13 Aug 2026"),
    ("52-week low (pre-scheme)", 2.14, "A$", "Google Finance, 52-week range shown before scheme announcement"),
    ("Last price (4 Dec 2026)", 3.035, "A$", "Kalkine, 4 Dec 2026 close"),
    ("Ordinary shares on issue (30 Jun 2026)", 2241.209765, "m", "FY26 Financial Report, Note 16: 2,241,209,765 shares"),
    ("Balance sheet (30 June 2026)", None, None, None),
    ("Net debt incl. leases and derivatives", 2288.7, "A$m", "FY26 Appendix 4E: borrowings 1,643.8 + leases 691.0 + derivatives 70.1 - cash 116.2"),
    ("  of which lease liabilities", 691.0, "A$m", "FY26 Financial Report, Note 21"),
    ("FY26 final dividend paid 8 Oct 2026 (per share)", 0.035, "A$", "FY26 Appendix 4E; paid after balance date so added to net debt"),
    ("Equity accounted investments", 74.8, "A$m", "FY26 balance sheet"),
    ("Non-controlling interests", 1.6, "A$m", "FY26 balance sheet"),
    ("FY26 underlying earnings", None, None, None),
    ("FY26 net revenue", 3736.7, "A$m", "FY26 results: net revenue (excl. landfill levies) up 13.1%"),
    ("FY26 underlying EBITDA (post-AASB 16)", 892.6, "A$m", "FY26 Financial Report, Note 5 segment table"),
    ("FY26 underlying EBIT", 470.2, "A$m", "FY26 results release"),
    ("FY26 lease principal repaid", 120.9, "A$m", "FY26 cash flow statement"),
    ("FY26 lease interest (estimate)", 38.0, "A$m", "Estimate: average lease liability ~A$676m x ~5.6%. Note 21 does not split interest; check against full note"),
    ("Tax rate", 0.30, "%", "Australian corporate tax rate"),
    ("Cost of capital", None, None, None),
    ("Risk-free rate (10-yr CGS yield)", 0.0475, "%", "Trading Economics: Australia 10-year yield 4.75% on 10 Dec 2026"),
    ("Market risk premium", 0.06, "%", "6.0% is the premium most Australian independent experts adopt; judgement"),
    ("Asset beta", 0.50, "x", "Key judgement. Peer asset betas (Comps sheet): median ~0.35, mean ~0.43, Cleanaway ~0.44, Clean Harbors ~0.72. 0.50 sits above the peer average for Cleanaway's industrial and oil-exposed segments"),
    ("Target gearing D/(D+E)", 0.30, "%", "Infrastructure-style waste peers run ~20-35% gearing; Cleanaway book gearing 43.1% (FY26)"),
    ("Pre-tax cost of debt", 0.06, "%", "FY27 guidance cash interest ~A$140m on gross debt incl. leases ~A$2.33b"),
    ("Terminal growth rate", 0.03, "%", "Long-run CPI ~2.5% plus population-driven volume growth; judgement"),
    ("Guidance check (FY27)", None, None, None),
    ("FY27 underlying EBIT guidance - low", 500, "A$m", "FY26 investor presentation, slide 19"),
    ("FY27 underlying EBIT guidance - high", 530, "A$m", "FY26 investor presentation, slide 19"),
    ("FY27 D&A guidance - mid", 445, "A$m", "FY26 investor presentation: A$435m-455m"),
    ("FY27 total capex guidance incl. timing (mid)", 445, "A$m", "FY26 investor presentation: A$400-410m plus ~A$40m timing"),
    ("Remediation spend FY27-FY29 (total)", 180, "A$m", "FY26 investor presentation: ~A$180m over FY27-FY29"),
]
NAMES = {}
r = 5
for label, val, unit, src in rows:
    if val is None:
        c = inp.cell(row=r, column=1, value=label); c.font = BOLD; c.fill = LIGHT
        for col in range(2, 5): inp.cell(row=r, column=col).fill = LIGHT
    else:
        inp.cell(row=r, column=1, value=label).font = BLACK
        fmt = PCT2 if unit == "%" else (PS if unit == "A$" else ("0.00" if unit == "x" else M))
        c = put(inp, f"B{r}", val, fmt)
        if label in ("Asset beta", "Market risk premium", "Terminal growth rate", "Target gearing D/(D+E)"):
            c.fill = YEL
        inp.cell(row=r, column=3, value=unit).font = BLACK
        inp.cell(row=r, column=4, value=src).font = SUB
        NAMES[label] = f"Inputs!$B${r}"
    r += 1

def N(label):
    return NAMES[label]

# derived
r += 1
inp.cell(row=r, column=1, value="Derived").font = BOLD; inp.cell(row=r, column=1).fill = LIGHT
r += 1
derived = [
    ("FY26 pre-AASB 16 EBITDA", f"={N('FY26 underlying EBITDA (post-AASB 16)')}-{N('FY26 lease principal repaid')}-{N('FY26 lease interest (estimate)')}", M, "Strips lease costs out so EBITDA compares with US GAAP peers"),
    ("Adjusted net debt (incl. Oct-26 dividend)", f"={N('Net debt incl. leases and derivatives')}+{N('FY26 final dividend paid 8 Oct 2026 (per share)')}*{N('Ordinary shares on issue (30 Jun 2026)')}", M, "Net debt plus final dividend paid after balance date"),
    ("Net debt excl. leases (adjusted)", "", M, "For EV/EBITDA on a pre-AASB 16 basis"),
    ("Other equity adjustments (EAI less NCI)", f"={N('Equity accounted investments')}-{N('Non-controlling interests')}", M, "Added to EV to reach equity value"),
    ("Scheme equity value", f"={N('Scheme consideration per share')}*{N('Ordinary shares on issue (30 Jun 2026)')}", M, ""),
    ("Scheme implied EV", "", M, "Equity + adjusted net debt - other adjustments"),
    ("Scheme EV / FY26 underlying EBIT", "", X, "Company quoted ~20x"),
    ("Scheme EV / FY26 underlying EBITDA (post-AASB 16)", "", X, ""),
    ("Scheme EV ex-leases / FY26 pre-AASB 16 EBITDA", "", X, ""),
    ("Premium to undisturbed price", f"={N('Scheme consideration per share')}/{N('Undisturbed share price (12 Aug 2026)')}-1", PCT, "Before adjusting for the 3.5c dividend; company quoted 32.1% on A$3.13"),
]
for label, f, fmt, note in derived:
    inp.cell(row=r, column=1, value=label).font = BLACK
    NAMES[label] = f"Inputs!$B${r}"
    if f: put(inp, f"B{r}", f, fmt)
    inp.cell(row=r, column=4, value=note).font = SUB
    r += 1
put(inp, NAMES["Net debt excl. leases (adjusted)"].split("!")[1].replace("$", ""), f"={N('Adjusted net debt (incl. Oct-26 dividend)')}-{N('  of which lease liabilities')}", M)
put(inp, NAMES["Scheme implied EV"].split("!")[1].replace("$", ""), f"={N('Scheme equity value')}+{N('Adjusted net debt (incl. Oct-26 dividend)')}-{N('Other equity adjustments (EAI less NCI)')}", M)
put(inp, NAMES["Scheme EV / FY26 underlying EBIT"].split("!")[1].replace("$", ""), f"={N('Scheme implied EV')}/{N('FY26 underlying EBIT')}", X)
put(inp, NAMES["Scheme EV / FY26 underlying EBITDA (post-AASB 16)"].split("!")[1].replace("$", ""), f"={N('Scheme implied EV')}/{N('FY26 underlying EBITDA (post-AASB 16)')}", X)
put(inp, NAMES["Scheme EV ex-leases / FY26 pre-AASB 16 EBITDA"].split("!")[1].replace("$", ""), f"=({N('Scheme implied EV')}-{N('  of which lease liabilities')})/{N('FY26 pre-AASB 16 EBITDA')}", X)

# ------------------------------------------------------------------ Historicals
his = sheet("Historicals", "Historical financial statements (statutory, A$m)", "Source: Cleanaway FY26 Consolidated Financial Report (ASX, 20 Aug 2026). Hardcoded from the report; check totals in rows marked 'check'.", [52, 12, 12, 40])
hdr(his, 4, ["Income statement", "FY25", "FY26", "Note"])
IS = [("Revenue", 3850.7, 4371.3), ("Other income", 23.6, 43.0), ("Labour-related expenses", -1370.8, -1626.1),
      ("Collection, recycling and waste disposal", -1098.0, -1232.9), ("Fleet operating expenses", -402.7, -424.8),
      ("Property expenses", -75.3, -78.4), ("Other expenses", -157.3, -275.6),
      ("Share of profits/(losses) of equity accounted investments", -9.1, 4.1),
      ("Loss on disposal of equity accounted investment", -16.9, 0.0), ("Depreciation and amortisation", -379.5, -419.7),
      ("Impairment of non-financial assets", 0.0, -31.7), ("Impairment of financial assets", 0.0, -14.5), ("Write-off of assets", -11.0, -4.1)]
r = 5
start = r
for lab, a, b in IS:
    his.cell(row=r, column=1, value=lab).font = BLACK
    put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r, column=1, value="Profit from operations (EBIT)").font = BOLD
put(his, f"B{r}", f"=SUM(B{start}:B{r-1})", M, BOLD); put(his, f"C{r}", f"=SUM(C{start}:C{r-1})", M, BOLD)
his.cell(row=r, column=4, value="check: report shows 353.7 / 310.6").font = SUB
ebit_r = r; r += 1
for lab, a, b in [("Net finance costs", -121.5, -164.4), ("Income tax expense", -73.7, -48.0)]:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r, column=1, value="Profit after tax").font = BOLD
put(his, f"B{r}", f"=B{ebit_r}+B{ebit_r+1}+B{ebit_r+2}", M, BOLD); put(his, f"C{r}", f"=C{ebit_r}+C{ebit_r+1}+C{ebit_r+2}", M, BOLD)
his.cell(row=r, column=4, value="check: report shows 158.5 / 98.2").font = SUB
r += 2
hdr(his, r, ["Underlying (non-IFRS) by segment", "FY25", "FY26", "Note"]); r += 1
SEG = [("Net revenue - Solid Waste Services", 2356.6, 2506.4), ("Net revenue - Oils & Technical, Health", 684.2, 676.0),
       ("Net revenue - Contract Resources & Industrial", 378.5, 669.7), ("Net revenue - eliminations", -116.6, -115.4)]
s0 = r
for lab, a, b in SEG:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r, column=1, value="Group net revenue").font = BOLD
put(his, f"B{r}", f"=SUM(B{s0}:B{r-1})", M, BOLD); put(his, f"C{r}", f"=SUM(C{s0}:C{r-1})", M, BOLD)
his.cell(row=r, column=4, value="check: 3,302.7 / 3,736.7").font = SUB; netrev_r = r; r += 1
SEGE = [("Underlying EBIT - Solid Waste Services", 371.2, 405.0), ("Underlying EBIT - Oils & Technical, Health", 84.1, 75.1),
        ("Underlying EBIT - Contract Resources & Industrial", 23.8, 55.9), ("Underlying EBIT - corporate and other", -67.3, -65.8)]
s1 = r
for lab, a, b in SEGE:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r-1, column=4, value="Plug to reported group total (corporate costs and equity accounted result)").font = SUB
his.cell(row=r, column=1, value="Group underlying EBIT").font = BOLD
put(his, f"B{r}", f"=SUM(B{s1}:B{r-1})", M, BOLD); put(his, f"C{r}", f"=SUM(C{s1}:C{r-1})", M, BOLD)
his.cell(row=r, column=4, value="check: 411.8 / 470.2").font = SUB; uebit_r = r; r += 1
his.cell(row=r, column=1, value="Underlying EBIT margin").font = BLACK
put(his, f"B{r}", f"=B{uebit_r}/B{netrev_r}", PCT); put(his, f"C{r}", f"=C{uebit_r}/C{netrev_r}", PCT); r += 2

hdr(his, r, ["Balance sheet (30 June)", "FY25", "FY26", "Note"]); r += 1
BS = [("Cash and cash equivalents", 86.5, 116.2), ("Trade and other receivables", 559.1, 665.6), ("Inventories", 65.1, 92.8),
      ("Other current assets", 58.6, 67.6), ("Property, plant and equipment", 1939.3, 2002.3), ("Right-of-use assets", 614.6, 642.4),
      ("Intangible assets", 3080.6, 3469.5), ("Equity accounted investments", 78.3, 74.8), ("Net deferred tax assets", 57.7, 48.9),
      ("Other non-current assets", 38.4, 50.5)]
b0 = r
for lab, a, b in BS:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r, column=1, value="Total assets").font = BOLD
put(his, f"B{r}", f"=SUM(B{b0}:B{r-1})", M, BOLD); put(his, f"C{r}", f"=SUM(C{b0}:C{r-1})", M, BOLD)
his.cell(row=r, column=4, value="check: 6,578.2 / 7,230.6").font = SUB; ta_r = r; r += 1
LI = [("Trade and other payables", 502.6, 658.1), ("Income tax payable", 63.3, 7.9), ("Borrowings", 1144.4, 1643.8),
      ("Lease liabilities", 660.6, 691.0), ("Derivative financial instruments", 18.1, 70.1), ("Employee entitlements", 127.3, 148.1),
      ("Provisions (mainly landfill remediation)", 711.1, 722.8), ("Other liabilities", 304.0, 270.6)]
l0 = r
for lab, a, b in LI:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1
his.cell(row=r, column=1, value="Total liabilities").font = BOLD
put(his, f"B{r}", f"=SUM(B{l0}:B{r-1})", M, BOLD); put(his, f"C{r}", f"=SUM(C{l0}:C{r-1})", M, BOLD)
his.cell(row=r, column=4, value="check: 3,531.4 / 4,212.4 (current + non-current combined)").font = SUB; tl_r = r; r += 1
his.cell(row=r, column=1, value="Net assets").font = BOLD
put(his, f"B{r}", f"=B{ta_r}-B{tl_r}", M, BOLD); put(his, f"C{r}", f"=C{ta_r}-C{tl_r}", M, BOLD)
his.cell(row=r, column=4, value="check: 3,046.8 / 3,018.2").font = SUB; r += 1
his.cell(row=r, column=1, value="Net debt (borrowings + leases + derivatives - cash)").font = BOLD
put(his, f"B{r}", f"=B{l0+2}+B{l0+3}+B{l0+4}-B{b0}", M, BOLD); put(his, f"C{r}", f"=C{l0+2}+C{l0+3}+C{l0+4}-C{b0}", M, BOLD)
his.cell(row=r, column=4, value="check: 1,736.6 / 2,288.7").font = SUB; r += 2

hdr(his, r, ["Cash flow (selected)", "FY25", "FY26", "Note"]); r += 1
CF = [("Net cash from operating activities", 457.2, 527.8), ("Payments for PP&E", -294.4, -285.0), ("Payments for intangibles", -40.7, -41.8),
      ("Payments for businesses (net of cash)", -6.1, -477.6), ("Repayment of lease liabilities", -99.7, -120.9),
      ("Dividends paid to ordinary holders", -115.4, -127.6)]
for lab, a, b in CF:
    his.cell(row=r, column=1, value=lab).font = BLACK; put(his, f"B{r}", a, M); put(his, f"C{r}", b, M); r += 1

# ------------------------------------------------------------------ Forecast
fc = sheet("Forecast", "Ten-year forecast and free cash flow to the firm (A$m)",
           "Years to 30 June. Blue rows are driver assumptions; FY27 is set inside company guidance (check rows at bottom).",
           [40] + [11] * 11)
years = ["FY26A"] + [f"FY{y}F" for y in range(27, 37)]
hdr(fc, 4, ["Driver / line item"] + years)
drivers = {
    "Net revenue growth": [None, .065, .06, .055, .05, .045, .04, .0375, .035, .0325, .03],
    "Underlying EBIT margin": [None, .129, .134, .139, .144, .146, .148, .15, .15, .15, .15],
    "D&A % of net revenue": [None, .112, .110, .109, .108, .108, .108, .108, .108, .108, .108],
    "Total capex % of net revenue (incl. new leases)": [None, .113, .110, .110, .110, .110, .110, .112, .113, .114, .115],
    "Change in NWC % of change in revenue": [None, .02, .02, .02, .02, .02, .02, .02, .02, .02, .02],
    "Landfill remediation cash spend": [None, 60, 60, 60, 45, 45, 45, 45, 45, 45, 45],
}
notes = {
    "Net revenue growth": "FY27 ~6.5% (guidance implies 6-8% EBIT growth plus margin); fades to terminal 3.0% by FY36",
    "Underlying EBIT margin": "FY26 12.6%. Blueprint 2030 targets >260bps expansion; reaches 14.4% by FY30, capped at 15%",
    "D&A % of net revenue": "FY27 guidance A$435-455m = ~11.2% of forecast revenue",
    "Total capex % of net revenue (incl. new leases)": "FY27 guidance ~A$445m incl. timing; steps up toward 11.5% so capex exceeds D&A in the terminal year",
    "Change in NWC % of change in revenue": "Low working capital intensity; FY26 working capital released cash",
    "Landfill remediation cash spend": "~A$180m over FY27-29 per guidance, then ~A$45m p.a. ongoing; tax-deductible",
}
rr = 5
DR = {}
for k, vals in drivers.items():
    fc.cell(row=rr, column=1, value=k).font = BLACK
    fc.cell(row=rr, column=1).comment = Comment(notes[k], "Model")
    for j, v in enumerate(vals):
        if v is not None:
            put(fc, f"{L(j+2)}{rr}", v, PCT if v < 1 else M)
    DR[k] = rr; rr += 1
rr += 1
lines = ["Net revenue", "Underlying EBIT", "D&A", "Underlying EBITDA", "Tax on EBIT", "NOPAT", "Plus: D&A", "Less: capex", "Less: change in NWC",
         "Less: remediation (after tax)", "Free cash flow to firm (FCFF)"]
LR = {}
for ln in lines:
    fc.cell(row=rr, column=1, value=ln).font = BOLD if ln in ("Net revenue", "Underlying EBIT", "Free cash flow to firm (FCFF)") else BLACK
    LR[ln] = rr; rr += 1
# FY26 actuals
put(fc, f"B{LR['Net revenue']}", f"={N('FY26 net revenue')}", M, GREEN)
put(fc, f"B{LR['Underlying EBIT']}", f"={N('FY26 underlying EBIT')}", M, GREEN)
put(fc, f"B{LR['Underlying EBITDA']}", f"={N('FY26 underlying EBITDA (post-AASB 16)')}", M, GREEN)
put(fc, f"B{LR['D&A']}", f"=B{LR['Underlying EBITDA']}-B{LR['Underlying EBIT']}", M)
tax = N("Tax rate")
for j in range(3, 13):
    c, p = L(j), L(j - 1)
    put(fc, f"{c}{LR['Net revenue']}", f"={p}{LR['Net revenue']}*(1+{c}{DR['Net revenue growth']})", M)
    put(fc, f"{c}{LR['Underlying EBIT']}", f"={c}{LR['Net revenue']}*{c}{DR['Underlying EBIT margin']}", M)
    put(fc, f"{c}{LR['D&A']}", f"={c}{LR['Net revenue']}*{c}{DR['D&A % of net revenue']}", M)
    put(fc, f"{c}{LR['Underlying EBITDA']}", f"={c}{LR['Underlying EBIT']}+{c}{LR['D&A']}", M)
    put(fc, f"{c}{LR['Tax on EBIT']}", f"=-{c}{LR['Underlying EBIT']}*{tax}", M)
    put(fc, f"{c}{LR['NOPAT']}", f"={c}{LR['Underlying EBIT']}+{c}{LR['Tax on EBIT']}", M)
    put(fc, f"{c}{LR['Plus: D&A']}", f"={c}{LR['D&A']}", M)
    put(fc, f"{c}{LR['Less: capex']}", f"=-{c}{LR['Net revenue']}*{c}{DR['Total capex % of net revenue (incl. new leases)']}", M)
    put(fc, f"{c}{LR['Less: change in NWC']}", f"=-({c}{LR['Net revenue']}-{p}{LR['Net revenue']})*{c}{DR['Change in NWC % of change in revenue']}", M)
    put(fc, f"{c}{LR['Less: remediation (after tax)']}", f"=-{c}{DR['Landfill remediation cash spend']}*(1-{tax})", M)
    put(fc, f"{c}{LR['Free cash flow to firm (FCFF)']}", f"=SUM({c}{LR['NOPAT']}:{c}{LR['Less: remediation (after tax)']})", M, BOLD)
    fc[f"{c}{LR['Free cash flow to firm (FCFF)']}"].border = TOP
for j in range(2, 13):
    fc[f"{L(j)}{LR['Free cash flow to firm (FCFF)']}"].border = TOP
rr = LR["Free cash flow to firm (FCFF)"] + 2
fc.cell(row=rr, column=1, value="Memo").font = BOLD; rr += 1
memo = {}
for ln in ["EBIT growth", "EBITDA margin", "Capex / D&A", "FCFF conversion (FCFF / NOPAT)"]:
    fc.cell(row=rr, column=1, value=ln).font = BLACK; memo[ln] = rr; rr += 1
for j in range(3, 13):
    c, p = L(j), L(j - 1)
    put(fc, f"{c}{memo['EBIT growth']}", f"={c}{LR['Underlying EBIT']}/{p}{LR['Underlying EBIT']}-1", PCT)
    put(fc, f"{c}{memo['EBITDA margin']}", f"={c}{LR['Underlying EBITDA']}/{c}{LR['Net revenue']}", PCT)
    put(fc, f"{c}{memo['Capex / D&A']}", f"=-{c}{LR['Less: capex']}/{c}{LR['D&A']}", X)
    put(fc, f"{c}{memo['FCFF conversion (FCFF / NOPAT)']}", f"={c}{LR['Free cash flow to firm (FCFF)']}/{c}{LR['NOPAT']}", PCT)
put(fc, f"B{memo['EBITDA margin']}", f"=B{LR['Underlying EBITDA']}/B{LR['Net revenue']}", PCT)
rr += 1
fc.cell(row=rr, column=1, value="Guidance checks (FY27)").font = BOLD; rr += 1
checks = [("FY27 EBIT inside A$500-530m guidance?", f'=IF(AND(C{LR["Underlying EBIT"]}>={N("FY27 underlying EBIT guidance - low")},C{LR["Underlying EBIT"]}<={N("FY27 underlying EBIT guidance - high")}),"Yes","NO")'),
          ("FY27 D&A vs guidance midpoint (A$m)", f"=C{LR['D&A']}-{N('FY27 D&A guidance - mid')}"),
          ("FY27 capex vs guidance midpoint (A$m)", f"=-C{LR['Less: capex']}-{N('FY27 total capex guidance incl. timing (mid)')}"),
          ("FY27-29 remediation vs guidance (A$m)", f"=SUM(C{DR['Landfill remediation cash spend']}:E{DR['Landfill remediation cash spend']})-{N('Remediation spend FY27-FY29 (total)')}")]
for lab, f in checks:
    fc.cell(row=rr, column=1, value=lab).font = BLACK
    put(fc, f"C{rr}", f, M); rr += 1
FC_FCFF = LR["Free cash flow to firm (FCFF)"]

# ------------------------------------------------------------------ WACC
wc = sheet("WACC", "Weighted average cost of capital", "CAPM cost of equity; asset beta relevered at target gearing (no-tax Harris-Pringle form, as commonly used in Australian expert reports).", [44, 14, 14, 14, 60])
hdr(wc, 4, ["Component", "Low", "Base", "High", "Comment"])
wrows = [
    ("Risk-free rate", f"={N('Risk-free rate (10-yr CGS yield)')}", f"={N('Risk-free rate (10-yr CGS yield)')}", f"={N('Risk-free rate (10-yr CGS yield)')}", PCT2, "Spot 10-year yield"),
    ("Market risk premium", f"={N('Market risk premium')}", f"={N('Market risk premium')}", f"={N('Market risk premium')}", PCT2, ""),
    ("Asset beta", f"={N('Asset beta')}-0.05", f"={N('Asset beta')}", f"={N('Asset beta')}+0.05", "0.00", "Base +/- 0.05"),
    ("Target gearing D/(D+E)", f"={N('Target gearing D/(D+E)')}", f"={N('Target gearing D/(D+E)')}", f"={N('Target gearing D/(D+E)')}", PCT, ""),
    ("Equity beta", "=B7/(1-B8)", "=C7/(1-C8)", "=D7/(1-D8)", "0.00", "Asset beta / (1 - gearing)"),
    ("Cost of equity", "=B5+B9*B6", "=C5+C9*C6", "=D5+D9*D6", PCT2, "CAPM"),
    ("Pre-tax cost of debt", f"={N('Pre-tax cost of debt')}-0.0025", f"={N('Pre-tax cost of debt')}", f"={N('Pre-tax cost of debt')}+0.0025", PCT2, ""),
    ("After-tax cost of debt", f"=B11*(1-{tax})", f"=C11*(1-{tax})", f"=D11*(1-{tax})", PCT2, ""),
    ("WACC (nominal, post-tax)", "=B10*(1-B8)+B12*B8", "=C10*(1-C8)+C12*C8", "=D10*(1-D8)+D12*D8", PCT2, "Used in DCF; DCF range uses Low and High"),
]
for i, (lab, a, b, c, fmt, cm) in enumerate(wrows):
    rr = 5 + i
    wc.cell(row=rr, column=1, value=lab).font = BOLD if lab.startswith("WACC") else BLACK
    for col, f in zip("BCD", (a, b, c)):
        put(wc, f"{col}{rr}", f, fmt, GREEN if f.startswith("=Inputs") else BLACK)
    wc.cell(row=rr, column=5, value=cm).font = SUB
WACC_BASE, WACC_LOW, WACC_HIGH = "WACC!$C$13", "WACC!$B$13", "WACC!$D$13"

# ------------------------------------------------------------------ Comps
cp = sheet("Comps", "Trading comparables (last-twelve-month, as at 10 Dec 2026)",
           "Source: stockanalysis.com statistics pages (S&P Global Market Intelligence data), read 11 Dec 2026. Local-currency billions. US GAAP peers report EBITDA before most lease costs.",
           [30, 8, 11, 11, 10, 10, 10, 10, 11, 11, 10, 40])
hdr(cp, 4, ["Company", "Ccy", "Mkt cap (b)", "EV (b)", "EV/EBITDA", "EV/EBIT", "Beta 5Y", "EBITDA mgn", "Net debt (b)", "Asset beta", "Rev gr. 3Y fcst", "Note"])
peers = [
    ("Waste Management (WM)", "USD", 95.99, 119.16, 15.24, 24.39, 0.37, .3026, 23.17, .0493, "Largest US integrated landfill and collection"),
    ("Republic Services (RSG)", "USD", 75.51, 89.69, 16.77, 25.99, 0.31, .3120, 14.18, .0507, "US integrated"),
    ("Waste Connections (WCN)", "USD", 44.45, 54.13, 17.01, 28.53, 0.42, .3238, 9.67, .0600, "US/Canada, secondary markets"),
    ("GFL Environmental (GFL)", "USD", 18.06, 26.63, 21.27, 88.75, 0.48, .2407, 8.51, .1601, "EV/EBIT distorted by acquisition amortisation; excluded from EBIT stats"),
    ("Casella Waste (CWST)", "USD", 6.33, 7.79, 18.13, 80.00, 0.68, .2128, 1.46, .0942, "EV/EBIT distorted by amortisation; excluded from EBIT stats"),
    ("Clean Harbors (CLH)", "USD", 15.02, 17.86, 13.46, 20.57, 0.86, .2043, 2.84, .0731, "Industrial and hazardous services; closest to Cleanaway's ETS segments"),
    ("Veolia (VIE)", "EUR", 26.62, 53.51, 8.36, 14.87, 0.95, .1295, 24.27, .0410, "IFRS 16 basis; diversified water/energy/waste"),
]
for i, p in enumerate(peers):
    rr = 5 + i
    cp.cell(row=rr, column=1, value=p[0]).font = BLACK
    cp.cell(row=rr, column=2, value=p[1]).font = BLACK
    for col, v, fmt in zip("CDEFGHI", p[2:9], ["#,##0.00", "#,##0.00", X, X, "0.00", PCT, "#,##0.00"]):
        put(cp, f"{col}{rr}", v, fmt)
    put(cp, f"J{rr}", f"=G{rr}*C{rr}/(C{rr}+I{rr})", "0.00")
    put(cp, f"K{rr}", p[9], PCT)
    cp.cell(row=rr, column=12, value=p[10]).font = SUB
last = 5 + len(peers) - 1
rr = last + 1
for lab, fn in [("Median", "MEDIAN"), ("Mean", "AVERAGE")]:
    cp.cell(row=rr, column=1, value=lab).font = BOLD
    put(cp, f"E{rr}", f"={fn}(E5:E{last})", X, BOLD)
    put(cp, f"F{rr}", f"={fn}(F5:F7,F10:F11)", X, BOLD)
    put(cp, f"J{rr}", f"={fn}(J5:J{last})", "0.00", BOLD)
    rr += 1
cp.cell(row=rr - 2, column=12, value="EV/EBIT stats exclude GFL and Casella").font = SUB
rr += 1
cp.cell(row=rr, column=1, value="Cleanaway (CWY) - reference").font = BOLD; rr += 1
cwy_rows = [
    ("Undisturbed EV (12 Aug 2026)", f"={N('Undisturbed share price (12 Aug 2026)')}*{N('Ordinary shares on issue (30 Jun 2026)')}+{N('Adjusted net debt (incl. Oct-26 dividend)')}-{N('Other equity adjustments (EAI less NCI)')}", M),
    ("Undisturbed EV / FY26 underlying EBIT", f"=C{rr}/{N('FY26 underlying EBIT')}", X),
    ("Undisturbed EV ex-leases / FY26 pre-AASB 16 EBITDA", f"=(C{rr}-{N('  of which lease liabilities')})/{N('FY26 pre-AASB 16 EBITDA')}", X),
]
base_rr = rr
for lab, f, fmt in cwy_rows:
    cp.cell(row=rr, column=1, value=lab).font = BLACK
    put(cp, f"C{rr}", f.replace(f"C{base_rr}", f"C{base_rr}"), fmt); rr += 1
rr += 1
cp.cell(row=rr, column=1, value="Comparables valuation of Cleanaway").font = BOLD; cp.cell(row=rr, column=1).fill = LIGHT; rr += 1
hdr(cp, rr, ["Step", "", "Low", "High", "", "", "", "", "", "", "", "Rationale"]); rr += 1
cv = rr
steps = [
    ("Selected EV / FY27F EBIT (minority)", 15.5, 17.5, X, "Below US majors (24-29x) for scale, landfill pricing power and growth; brackets Cleanaway's own undisturbed ~16x FY26 and Clean Harbors/Veolia"),
    ("FY27F underlying EBIT (forecast)", "=Forecast!$C$" + str(LR["Underlying EBIT"]), "=Forecast!$C$" + str(LR["Underlying EBIT"]), M, "Forecast sheet, inside guidance"),
    ("Enterprise value (minority)", f"=C{cv}*C{cv+1}", f"=D{cv}*D{cv+1}", M, ""),
    ("Less adjusted net debt, plus EAI less NCI", f"=-{N('Adjusted net debt (incl. Oct-26 dividend)')}+{N('Other equity adjustments (EAI less NCI)')}", f"=-{N('Adjusted net debt (incl. Oct-26 dividend)')}+{N('Other equity adjustments (EAI less NCI)')}", M, ""),
    ("Equity value (minority)", f"=C{cv+2}+C{cv+3}", f"=D{cv+2}+D{cv+3}", M, ""),
    ("Control premium", 0.25, 0.35, PCT, "Australian observed takeover premiums typically 20-40%; Bingo 33%, this deal 32%"),
    ("Equity value (control)", f"=C{cv+4}*(1+C{cv+5})", f"=D{cv+4}*(1+D{cv+5})", M, ""),
    ("Value per share (control)", f"=C{cv+6}/{N('Ordinary shares on issue (30 Jun 2026)')}", f"=D{cv+6}/{N('Ordinary shares on issue (30 Jun 2026)')}", PS, ""),
]
for i, (lab, a, b, fmt, note) in enumerate(steps):
    cp.cell(row=cv + i, column=1, value=lab).font = BOLD if "per share" in lab else BLACK
    put(cp, f"C{cv+i}", a, fmt); put(cp, f"D{cv+i}", b, fmt)
    if isinstance(a, float): cp[f"C{cv+i}"].fill = YEL; cp[f"D{cv+i}"].fill = YEL
    cp.cell(row=cv + i, column=12, value=note).font = SUB
COMP_LOW, COMP_HIGH = f"Comps!$C${cv+7}", f"Comps!$D${cv+7}"

# ------------------------------------------------------------------ Precedents
pr = sheet("Precedents", "Precedent transactions (control multiples)", "Multiples as reported by the parties or computed from reported EV and earnings. Sources in column H.",
           [30, 18, 9, 11, 13, 11, 11, 70])
hdr(pr, 4, ["Target", "Acquirer", "Year", "EV (b, local)", "Multiple", "Basis", "Premium", "Source"])
deals = [
    ("BINGO Industries", "Macquarie (MIRA)", "2021", 2.6, 19.5, "LTM EBITDA", 0.33, "Infrastructure Investor / Rask Media: EV A$2.6b, 19.5x LTM Dec-20 EBITDA (15.1x FY22 consensus), 33% premium to 1m VWAP"),
    ("BINGO Industries (forward)", "Macquarie (MIRA)", "2021", 2.6, 15.1, "Fwd EBITDA", None, "Rask Media: ~15.1x FY22 consensus EBITDA"),
    ("US Ecology", "Republic Services", "2022", 2.2, "=D7/0.156", "LTM adj. EBITDA", None, "Republic/Waste360: EV US$2.2b incl. ~US$0.7b net debt; LTM Sep-21 adj. EBITDA US$156m"),
    ("Contract Resources", "Cleanaway", "2025", 0.377, 7.3, "Fwd EBITDA (pre-syn.)", None, "Cleanaway ASX 20 Mar 2025 / Quartr: A$377m EV, 7.3x FY25F pre-synergies (5.9x post)"),
    ("Stericycle", "WM", "2024", 7.2, None, "n/a", 0.24, "WM release: EV US$7.2b; 24% premium to 60-day VWAP (EBITDA multiple not disclosed)"),
    ("Cleanaway (this deal)", "EQT Infrastructure", "2026", f"={N('Scheme implied EV')}/1000", f"={N('Scheme EV ex-leases / FY26 pre-AASB 16 EBITDA')}", "LTM pre-AASB16 EBITDA", f"={N('Premium to undisturbed price')}", "Inputs sheet; reference only, excluded from statistics"),
]
for i, d in enumerate(deals):
    rr = 5 + i
    for col, v in zip("ABC", d[:3]): pr[f"{col}{rr}"] = v; pr[f"{col}{rr}"].font = BLACK
    put(pr, f"D{rr}", d[3], "#,##0.00")
    if d[4] is not None: put(pr, f"E{rr}", d[4], X)
    pr[f"F{rr}"] = d[5]; pr[f"F{rr}"].font = BLACK
    if d[6] is not None: put(pr, f"G{rr}", d[6], PCT)
    pr[f"H{rr}"] = d[7]; pr[f"H{rr}"].font = SUB
rr = 12
pr.cell(row=rr, column=1, value="Median EBITDA multiple (rows 5-8)").font = BOLD
put(pr, f"E{rr}", "=MEDIAN(E5:E8)", X, BOLD); rr += 2
pr.cell(row=rr, column=1, value="Precedent valuation of Cleanaway").font = BOLD; pr.cell(row=rr, column=1).fill = LIGHT; rr += 1
hdr(pr, rr, ["Step", "", "", "Low", "High", "", "", "Rationale"]); rr += 1
pv = rr
psteps = [
    ("Selected EV / LTM pre-AASB 16 EBITDA (control)", 11.5, 13.5, X, "Below Bingo's LTM 19.5x (struck on depressed COVID earnings; 15.1x forward) and US Ecology 14.1x; above the 7.3x small-cap industrial deal. Cleanaway's larger, lower-margin industrial mix supports the lower half"),
    ("FY26 pre-AASB 16 EBITDA", f"={N('FY26 pre-AASB 16 EBITDA')}", f"={N('FY26 pre-AASB 16 EBITDA')}", M, ""),
    ("EV excluding leases", f"=D{pv}*D{pv+1}", f"=E{pv}*E{pv+1}", M, ""),
    ("Less net debt excl. leases, plus EAI less NCI", f"=-{N('Net debt excl. leases (adjusted)')}+{N('Other equity adjustments (EAI less NCI)')}", f"=-{N('Net debt excl. leases (adjusted)')}+{N('Other equity adjustments (EAI less NCI)')}", M, ""),
    ("Equity value (control)", f"=D{pv+2}+D{pv+3}", f"=E{pv+2}+E{pv+3}", M, ""),
    ("Value per share (control)", f"=D{pv+4}/{N('Ordinary shares on issue (30 Jun 2026)')}", f"=E{pv+4}/{N('Ordinary shares on issue (30 Jun 2026)')}", PS, ""),
]
for i, (lab, a, b, fmt, note) in enumerate(psteps):
    pr.cell(row=pv + i, column=1, value=lab).font = BOLD if "per share" in lab else BLACK
    put(pr, f"D{pv+i}", a, fmt); put(pr, f"E{pv+i}", b, fmt)
    if isinstance(a, float): pr[f"D{pv+i}"].fill = YEL; pr[f"E{pv+i}"].fill = YEL
    pr.cell(row=pv + i, column=8, value=note).font = SUB
PREC_LOW, PREC_HIGH = f"Precedents!$D${pv+5}", f"Precedents!$E${pv+5}"

# ------------------------------------------------------------------ DCF
dc = sheet("DCF", "Discounted cash flow valuation (control basis, 100% equity)",
           "Valuation date 30 June 2026 (latest audited balance sheet); mid-year discounting; Gordon growth terminal value on FY36 FCFF.",
           [40] + [11] * 11)
hdr(dc, 4, ["Line item"] + years)
put(dc, "A5", "FCFF (A$m)", font=BLACK)
put(dc, "A6", "Discount period (mid-year, years)", font=BLACK)
put(dc, "A7", "Discount factor @ base WACC", font=BLACK)
put(dc, "A8", "PV of FCFF", font=BLACK)
for j in range(3, 13):
    c = L(j)
    put(dc, f"{c}5", f"=Forecast!{c}{FC_FCFF}", M, GREEN)
    put(dc, f"{c}6", j - 2.5, "0.0")
    put(dc, f"{c}7", f"=1/(1+{WACC_BASE})^{c}6", "0.0000")
    put(dc, f"{c}8", f"={c}5*{c}7", M)
rows_dcf = [
    ("Base WACC", f"={WACC_BASE}", PCT2),
    ("Terminal growth", f"={N('Terminal growth rate')}", PCT2),
    ("Sum of PV of FCFF FY27-36", "=SUM(C8:L8)", M),
    ("Terminal value at FY36 (end of year)", "=L5*(1+B11)/(B10-B11)", M),
    ("PV of terminal value", "=B13/(1+B10)^10", M),
    ("Enterprise value", "=B12+B14", M),
    ("TV share of EV", "=B14/B15", PCT),
    ("Less adjusted net debt", f"=-{N('Adjusted net debt (incl. Oct-26 dividend)')}", M),
    ("Plus EAI less NCI", f"={N('Other equity adjustments (EAI less NCI)')}", M),
    ("Equity value", "=B15+B17+B18", M),
    ("Value per share", f"=B19/{N('Ordinary shares on issue (30 Jun 2026)')}", PS),
    ("Implied EV / FY26 underlying EBIT", f"=B15/{N('FY26 underlying EBIT')}", X),
    ("Implied EV / FY27F underlying EBIT", f"=B15/Forecast!C{LR['Underlying EBIT']}", X),
    ("Implied terminal EV / FY36 EBITDA (exit-multiple check)", f"=B13/Forecast!L{LR['Underlying EBITDA']}", X),
]
for i, (lab, f, fmt) in enumerate(rows_dcf):
    rr = 10 + i
    dc.cell(row=rr, column=1, value=lab).font = BOLD if lab in ("Enterprise value", "Equity value", "Value per share") else BLACK
    put(dc, f"B{rr}", f, fmt, BOLD if lab == "Value per share" else None)
# sensitivity grid: value per share by WACC and g
rr = 26
dc.cell(row=rr, column=1, value="Sensitivity: value per share (A$) by WACC (down) and terminal growth (across)").font = BOLD; rr += 1
gs = [0.0250, 0.0275, 0.0300, 0.0325, 0.0350]
ws_ = [-0.0075, -0.005, -0.0025, 0, 0.0025, 0.005, 0.0075]
put(dc, f"A{rr}", "WACC \\ g", font=BOLD)
for k, g in enumerate(gs):
    put(dc, f"{L(k+2)}{rr}", g, PCT2)
grid_top = rr + 1
for i, dw in enumerate(ws_):
    r2 = grid_top + i
    put(dc, f"A{r2}", f"={WACC_BASE}+({dw})", PCT2)
    for k in range(len(gs)):
        gc = f"{L(k+2)}${rr}"
        w = f"$A{r2}"
        f = (f"=((SUMPRODUCT($C$5:$L$5,1/(1+{w})^$C$6:$L$6)"
             f"+$L$5*(1+{gc})/({w}-{gc})/(1+{w})^10)"
             f"-{N('Adjusted net debt (incl. Oct-26 dividend)')}+{N('Other equity adjustments (EAI less NCI)')})"
             f"/{N('Ordinary shares on issue (30 Jun 2026)')}")
        put(dc, f"{L(k+2)}{r2}", f, PS2)
grid_bot = grid_top + len(ws_) - 1
# DCF range = WACC base +/-0.5% with g 2.75%-3.25%
rr = grid_bot + 2
dc.cell(row=rr, column=1, value="DCF range adopted (WACC base +/-0.25%, g 2.75%-3.25%)").font = BOLD
put(dc, f"B{rr}", f"=MIN(C{grid_top+2}:E{grid_top+4})", PS2, BOLD)
put(dc, f"C{rr}", f"=MAX(C{grid_top+2}:E{grid_top+4})", PS2, BOLD)
dc.cell(row=rr, column=4, value="low / high").font = SUB
DCF_LOW, DCF_HIGH, DCF_BASE = f"DCF!$B${rr}", f"DCF!$C${rr}", "DCF!$B$20"
rr += 2
dc.cell(row=rr, column=1, value="Scenario: margin path (FY30+ EBIT margin) - value per share").font = BOLD; rr += 1
dc.cell(row=rr, column=1, value="Run by changing Forecast row 'Underlying EBIT margin'; base case caps at 15.0%.").font = SUB

# ------------------------------------------------------------------ LBO
lb = sheet("LBO", "LBO cross-check: what return does EQT earn at A$3.095, and what could it pay?",
           "Simplified 7-year hold (FY27-FY33). All FCFF after interest sweeps debt. Exit at FY33. Infrastructure funds typically target ~10-12% equity IRRs.",
           [46, 14, 11, 11, 11, 11, 11, 11, 11, 50])
lbo_in = [
    ("Entry price per share", f"={N('Scheme consideration per share')}", PS, "Scheme consideration"),
    ("Entry enterprise value", f"=B5*{N('Ordinary shares on issue (30 Jun 2026)')}+{N('Adjusted net debt (incl. Oct-26 dividend)')}-{N('Other equity adjustments (EAI less NCI)')}", M, ""),
    ("Transaction costs (% of EV)", 0.02, PCT, "Advisers, stamp duty, financing fees; judgement"),
    ("Acquisition debt / FY26 pre-AASB 16 EBITDA", 6.0, X, "Infrastructure-style leverage for a defensive, contracted business; judgement"),
    ("Acquisition debt", f"=B8*{N('FY26 pre-AASB 16 EBITDA')}", M, ""),
    ("Lease liabilities assumed", f"={N('  of which lease liabilities')}", M, "Leases stay in place"),
    ("Sponsor equity", "=B6*(1+B7)-B9-B10", M, "Total uses less debt and leases"),
    ("Interest rate on acquisition debt", 0.0675, PCT2, "BBSW ~4.3% plus ~2.25-2.5% margin; judgement"),
    ("Exit EV / FY33 underlying EBIT", 16.0, X, "Set at Cleanaway's own undisturbed trading multiple (~16.2x FY26 EBIT), below the ~19.6x entry, so no multiple expansion is assumed"),
]
for i, (lab, f, fmt, note) in enumerate(lbo_in):
    rr = 5 + i
    lb.cell(row=rr, column=1, value=lab).font = BLACK
    put(lb, f"B{rr}", f, fmt)
    if isinstance(f, float): lb[f"B{rr}"].fill = YEL
    lb.cell(row=rr, column=10, value=note).font = SUB
hdr(lb, 15, ["Debt schedule (A$m)", "FY26", "FY27", "FY28", "FY29", "FY30", "FY31", "FY32", "FY33", ""])
lab_rows = ["FCFF (from Forecast)", "Interest after tax", "Cash available for debt paydown", "Opening debt", "Closing debt", "Leverage (debt / pre-AASB16 EBITDA proxy)"]
for i, lab in enumerate(lab_rows):
    lb.cell(row=16 + i, column=1, value=lab).font = BLACK
put(lb, "B20", "=B9", M)
for j in range(3, 10):
    c, p = L(j), L(j - 1)
    put(lb, f"{c}16", f"=Forecast!{c}{FC_FCFF}", M, GREEN)
    put(lb, f"{c}17", f"=-{p}20*$B$12*(1-{tax})", M)
    put(lb, f"{c}18", f"={c}16+{c}17", M)
    put(lb, f"{c}19", f"={p}20", M)
    put(lb, f"{c}20", f"=MAX({c}19-{c}18,0)", M)
    put(lb, f"{c}21", f"={c}20/(Forecast!{c}{LR['Underlying EBITDA']}-{N('FY26 lease principal repaid')}-{N('FY26 lease interest (estimate)')})", X)
outs = [
    ("Exit EV (FY33 EBIT x exit multiple)", f"=Forecast!I{LR['Underlying EBIT']}*B13", M),
    ("Less closing debt and leases at exit", "=-I20-B10", M),
    ("Exit equity value", "=B23+B24", M),
    ("Equity multiple (MOIC)", "=B25/B11", X),
    ("Equity IRR (7 years)", "=(B25/B11)^(1/7)-1", PCT),
    ("Max entry equity at 10% target IRR", "=B25/1.10^7", M),
    ("Max price per share at 10% IRR", f"=(B28+B9+B10-B6*B7-{N('Adjusted net debt (incl. Oct-26 dividend)')}+{N('Other equity adjustments (EAI less NCI)')})/{N('Ordinary shares on issue (30 Jun 2026)')}", PS),
    ("Max entry equity at 12% target IRR", "=B25/1.12^7", M),
    ("Max price per share at 12% IRR", f"=(B30+B9+B10-B6*B7-{N('Adjusted net debt (incl. Oct-26 dividend)')}+{N('Other equity adjustments (EAI less NCI)')})/{N('Ordinary shares on issue (30 Jun 2026)')}", PS),
]
for i, (lab, f, fmt) in enumerate(outs):
    rr = 23 + i
    lb.cell(row=rr, column=1, value=lab).font = BOLD if "IRR" in lab or "price" in lab else BLACK
    put(lb, f"B{rr}", f, fmt)
lb.cell(row=29, column=10, value="Approximation: transaction costs held at the scheme level; refine with a full sources-and-uses if needed").font = SUB
LBO_LOW, LBO_HIGH = "LBO!$B$31", "LBO!$B$29"

# ------------------------------------------------------------------ Summary
sm = sheet("Valuation Summary", "Valuation summary and opinion", "Control-basis value per Cleanaway share (A$). DCF is the primary method; multiples are cross-checks.",
           [46, 12, 12, 12, 12, 60])
hdr(sm, 4, ["Method", "Low", "High", "Mid", "Bar length", "Comment"])
meth = [
    ("Pre-bid trading range (52-wk low to undisturbed)", f"={N('52-week low (pre-scheme)')}", f"={N('Undisturbed share price (12 Aug 2026)')}", "Minority basis; reference only"),
    ("Trading comparables + control premium", f"={COMP_LOW}", f"={COMP_HIGH}", "Cross-check"),
    ("Precedent transactions", f"={PREC_LOW}", f"={PREC_HIGH}", "Cross-check"),
    ("DCF (primary)", f"={DCF_LOW}", f"={DCF_HIGH}", "Primary method: WACC base +/-0.25%, g 2.75-3.25%"),
    ("LBO ability-to-pay (12% to 10% IRR)", f"={LBO_LOW}", f"={LBO_HIGH}", "What a financial buyer could pay"),
]
for i, (lab, a, b, cm) in enumerate(meth):
    rr = 5 + i
    sm.cell(row=rr, column=1, value=lab).font = BLACK
    put(sm, f"B{rr}", a, PS2, GREEN); put(sm, f"C{rr}", b, PS2, GREEN)
    put(sm, f"D{rr}", f"=AVERAGE(B{rr}:C{rr})", PS2)
    put(sm, f"E{rr}", f"=C{rr}-B{rr}", PS2)
    sm.cell(row=rr, column=6, value=cm).font = SUB
rr = 11
sm.cell(row=rr, column=1, value="Assessed value range (control basis)").font = BOLD
put(sm, f"B{rr}", "=ROUND(AVERAGE(B7,B8)*20,0)/20", PS2, BOLD)
put(sm, f"C{rr}", "=ROUND(AVERAGE(C7,C8)*20,0)/20", PS2, BOLD)
put(sm, f"D{rr}", "=AVERAGE(B11:C11)", PS2, BOLD)
sm.cell(row=rr, column=6, value="Equal weight to the DCF (primary, intrinsic) and precedent transactions (market evidence of control value); trading comps are a sense-check only. Rounded to 5 cents").font = SUB
rr = 12
sm.cell(row=rr, column=1, value="Scheme consideration").font = BOLD
put(sm, f"B{rr}", f"={N('Scheme consideration per share')}", PS, GREEN)
rr = 13
sm.cell(row=rr, column=1, value="Position of offer in range (0% = low, 100% = high)").font = BLACK
put(sm, f"B{rr}", "=(B12-B11)/(C11-B11)", PCT)
rr = 14
sm.cell(row=rr, column=1, value="FAIR? (offer at or above low end of range)").font = BOLD
put(sm, f"B{rr}", '=IF(B12>=B11,"FAIR","NOT FAIR")', None, BOLD)
rr = 15
sm.cell(row=rr, column=1, value="Premium of offer to DCF base value").font = BLACK
put(sm, f"B{rr}", f"={N('Scheme consideration per share')}/{DCF_BASE}-1", PCT)
rr = 16
sm.cell(row=rr, column=1, value="Premium to undisturbed price (before dividend)").font = BLACK
put(sm, f"B{rr}", f"={N('Premium to undisturbed price')}", PCT, GREEN)
sm.cell(row=18, column=1, value="Reasonableness factors (qualitative) are set out in the written report: premium, absence of a superior proposal, likely share price without the scheme, special dividend franking, ticking fee, break fee.").font = SUB

# football field chart
ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100
ch.title = "Value per share by method (A$)"
data1 = Reference(sm, min_col=2, min_row=4, max_row=9)
data2 = Reference(sm, min_col=5, min_row=4, max_row=9)
cats = Reference(sm, min_col=1, min_row=5, max_row=9)
s1 = Series(Reference(sm, min_col=2, min_row=5, max_row=9), title="Low")
s1.graphicalProperties.noFill = True; s1.graphicalProperties.line.noFill = True
s2 = Series(Reference(sm, min_col=5, min_row=5, max_row=9), title="Range")
s2.graphicalProperties.solidFill = "1F3864"
ch.series.append(s1); ch.series.append(s2)
ch.set_categories(cats)
ch.y_axis.title = "A$ per share"; ch.y_axis.scaling.min = 1.5; ch.y_axis.scaling.max = 4.5
ch.legend = None
ch.roundedCorners = False
ch.x_axis.delete = False; ch.y_axis.delete = False
ch.title.overlay = False
ch.height = 8; ch.width = 18
sm.add_chart(ch, "A20")

# ------------------------------------------------------------------ Cover content
cov["A4"] = "Key outputs"; cov["A4"].font = BOLD
outs_c = [("Scheme consideration (A$/share)", f"={N('Scheme consideration per share')}", PS),
          ("Assessed value range - low", "='Valuation Summary'!B11", PS2),
          ("Assessed value range - high", "='Valuation Summary'!C11", PS2),
          ("Opinion on fairness", "='Valuation Summary'!B14", None),
          ("DCF base value per share", f"={DCF_BASE}", PS2),
          ("Base WACC", f"={WACC_BASE}", PCT2),
          ("Scheme EV / FY26 underlying EBIT", f"={N('Scheme EV / FY26 underlying EBIT')}", X),
          ("EQT equity IRR at scheme price", "=LBO!B27", PCT)]
for i, (lab, f, fmt) in enumerate(outs_c):
    cov.cell(row=5 + i, column=1, value=lab).font = BLACK
    put(cov, f"B{5+i}", f, fmt, GREEN)
cov["A15"] = "Sheets"; cov["A15"].font = BOLD
for i, (s, d) in enumerate([("Inputs", "Every hardcoded number with its source"), ("Historicals", "FY25-FY26 statements and segments, with tie-out checks"),
                            ("Forecast", "Ten-year driver-based forecast to FCFF, checked against FY27 guidance"), ("WACC", "CAPM cost of capital, low/base/high"),
                            ("DCF", "Valuation, terminal value checks, WACC x growth sensitivity"), ("Comps", "Seven listed peers and the comparables valuation"),
                            ("Precedents", "Control transactions and the precedent valuation"), ("LBO", "Sponsor return at the offer and maximum price at 10-12% IRR"),
                            ("Valuation Summary", "Football field, assessed range and fairness test")]):
    cov.cell(row=16 + i, column=1, value=s).font = BLACK
    cov.cell(row=16 + i, column=4, value=d).font = SUB
cov["A27"] = "Colour code: blue = input, black = formula, green = link to another sheet, yellow fill = key judgement."; cov["A27"].font = SUB
cov["A28"] = "Not investment advice. Built from public information only; an actual independent expert has non-public management forecasts."; cov["A28"].font = SUB

for ws in wb.worksheets:
    ws.freeze_panes = "B5" if ws.title in ("Forecast", "DCF") else None
wb.save("Cleanaway_Shadow_IER_Model.xlsx")
print("saved")
