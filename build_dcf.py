"""
Corning (GLW) - Discounted Cash Flow Model
------------------------------------------
Builds output/GLW_DCF.xlsx: a five-year unlevered free cash flow DCF with
bear / base / bull scenarios anchored to Corning's Springboard targets,
a CAPM-based WACC, perpetuity-growth and exit-multiple terminal values,
a reverse DCF, and sensitivity tables.

Every output cell is a live Excel formula. Change the scenario selector or any
blue input on the Assumptions / WACC tabs and the whole model recalculates.

Usage:  python build_dcf.py
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = Path(__file__).parent / "output" / "GLW_DCF.xlsx"

# ---------------------------------------------------------------------------
# Inputs (all $mm unless noted). Sources are written next to each input.
# ---------------------------------------------------------------------------
YEARS_HIST = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "LTM Jun-26"]
HIST = {
    "Revenue":            [14082, 14189, 12588, 13118, 15629, 16964],
    "Operating income":   [2293, 1838, 1191, 1326, 2324, 2649],
    "D&A":                [1481, 1452, 1369, 1350, 1347, 1436],
    "Capex":              [1637, 1604, 1390, 965, 1282, 1520],
    "Operating cash flow": [3412, 2615, 2005, 1939, 2695, 3915],
    "Receivables":        [2004, 1721, 1572, 2053, 2779, 3385],
    "Inventory":          [2481, 2904, 2666, 2724, 3077, 3426],
    "Accounts payable":   [1612, 1804, 1466, 1472, 1979, 2361],
    "Effective tax rate": [0.2024, 0.2287, 0.2059, 0.2718, 0.1511, None],
}
HIST_SRC = ("Source: StockAnalysis.com GLW income statement, balance sheet and cash flow pages "
            "(FY = Dec year-end; LTM to 30 Jun 2026); effective tax rates per Corning 10-K.")

YEARS_PROJ = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
GROWTH = {  # revenue growth by scenario
    "Bear": [0.15, 0.08, 0.06, 0.05, 0.04],
    "Base": [0.212, 0.12, 0.12, 0.11, 0.07],
    "Bull": [0.24, 0.18, 0.15, 0.14, 0.09],
}
MARGIN = {  # EBIT margin by scenario
    "Bear": [0.160, 0.165, 0.170, 0.170, 0.170],
    "Base": [0.185, 0.195, 0.200, 0.200, 0.200],
    "Bull": [0.195, 0.205, 0.215, 0.220, 0.220],
}
DA_PCT = [0.080, 0.0775, 0.075, 0.0725, 0.070]
CAPEX_PCT = [0.095, 0.090, 0.085, 0.080, 0.075]

# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------
F = "Arial"
BLUE = Font(name=F, size=10, color="0000FF")
BLACK = Font(name=F, size=10)
GREEN = Font(name=F, size=10, color="008000")
BOLD = Font(name=F, size=10, bold=True)
BOLD_GREEN = Font(name=F, size=10, bold=True, color="008000")
TITLE = Font(name=F, size=14, bold=True, color="1F3864")
SECTION = Font(name=F, size=10, bold=True, color="FFFFFF")
NOTE = Font(name=F, size=9, italic=True, color="595959")
NAVY = PatternFill("solid", fgColor="1F3864")
YELLOW = PatternFill("solid", fgColor="FFFF00")
KEY = PatternFill("solid", fgColor="D9E1F2")
TOP = Border(top=Side(style="thin", color="000000"))

USD = '$#,##0;($#,##0);"-"'
PX = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
X = '0.0"x";(0.0"x");"-"'
NUM = '#,##0.0;(#,##0.0);"-"'
FAC = '0.000'


def put(ws, ref, value, font=BLACK, fmt=None, fill=None, bold=False):
    c = ws[ref]
    c.value = value
    c.font = Font(name=F, size=10, bold=True, color=font.color) if bold else font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def section(ws, row, text, ncols):
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = NAVY
    c = ws.cell(row=row, column=1, value=text)
    c.font = SECTION


def head(ws, text, sub, widths):
    ws["A1"] = text
    ws["A1"].font = TITLE
    ws["A2"] = sub
    ws["A2"].font = NOTE
    ws.sheet_view.showGridLines = False
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w


def year_row(ws, row, labels, start_col=2):
    for i, y in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=y)
        c.font = SECTION
        c.fill = NAVY
        c.alignment = Alignment(horizontal="right")


# ---------------------------------------------------------------------------
def build():
    wb = Workbook()

    # ======================= Summary =======================
    sm = wb.active
    sm.title = "Summary"

    # ======================= Assumptions =======================
    a = wb.create_sheet("Assumptions")
    head(a, "Assumptions", "$ in millions except per-share data. Blue = input; yellow = key lever.",
         [34, 12, 12, 12, 12, 12, 70])

    section(a, 4, "Market data", 7)
    rows = [
        (5, "Share price ($)", 118.17, PX, "Nasdaq.com historical quotes: closing price, 1 Dec 2026"),
        (6, "Shares outstanding (mm)", 861.4, NUM, "CNBC / StockAnalysis, latest filing"),
        (7, "Total debt ($mm)", 9379, USD, "Balance sheet, 30 Jun 2026 (StockAnalysis)"),
        (8, "Cash & equivalents ($mm)", 2504, USD, "Balance sheet, 30 Jun 2026 (StockAnalysis)"),
        (9, "Minority interest ($mm)", 567, USD, "Balance sheet, 30 Jun 2026 (StockAnalysis)"),
    ]
    for r, label, v, fmt, src in rows:
        put(a, f"A{r}", label)
        put(a, f"B{r}", v, BLUE, fmt)
        put(a, f"G{r}", src, NOTE)
    put(a, "A10", "Market capitalisation ($mm)")
    put(a, "B10", "=B5*B6", BLACK, USD)
    put(a, "A11", "Net debt ($mm)")
    put(a, "B11", "=B7-B8", BLACK, USD)

    section(a, 13, "Scenario", 7)
    put(a, "A14", "Scenario selector (1 = Bear, 2 = Base, 3 = Bull)")
    put(a, "B14", 2, BLUE, "0", YELLOW)
    put(a, "G14", "Change this cell to switch every projection in the model.", NOTE)
    put(a, "A15", "Active scenario")
    put(a, "B15", '=CHOOSE(B14,"Bear","Base","Bull")', BOLD)

    section(a, 17, "General assumptions", 7)
    gen = [
        (18, "Tax rate", 0.18, PCT, "Between FY2025 effective rate (15.1%) and 5-yr average (~21%)"),
        (19, "Net working capital, % of revenue", 0.24, PCT,
         "(Receivables + inventory - payables) / revenue: 24.8% FY2025, 26.2% LTM"),
        (20, "Terminal growth rate", 0.03, PCT, "Long-run nominal GDP-type growth"),
        (21, "Exit EV / EBITDA multiple (x)", 15.0, X,
         "Peer 25th percentile in the GLW trading comps is 15.1x (median 26.6x) at 1 Dec 2026 closes; a mature multiple for year 5"),
        (22, "FY2026E revenue ($mm)", 19440, USD,
         "Analyst consensus, StockAnalysis forecast page (Nov 2026); base year for projections"),
    ]
    for r, label, v, fmt, src in gen:
        put(a, f"A{r}", label)
        put(a, f"B{r}", v, BLUE, fmt, YELLOW if r in (20, 21) else None)
        put(a, f"G{r}", src, NOTE)
    put(a, "A23", "Valuation date")
    put(a, "B23", "31-Dec-2026", BLUE)
    put(a, "G23", "Cash flows discounted with mid-year convention from this date", NOTE)

    def scen_block(top, title, data, fmt, note):
        section(a, top, title, 7)
        year_row(a, top, YEARS_PROJ)
        for k, name in enumerate(["Bear", "Base", "Bull"]):
            r = top + 1 + k
            put(a, f"A{r}", name)
            for i, v in enumerate(data[name]):
                put(a, f"{chr(66 + i)}{r}", v, BLUE, fmt)
        r = top + 4
        put(a, f"A{r}", "Selected", BOLD)
        for i in range(5):
            col = chr(66 + i)
            put(a, f"{col}{r}", f"=CHOOSE($B$14,{col}{top + 1},{col}{top + 2},{col}{top + 3})",
                BOLD, fmt, KEY)
        put(a, f"G{top + 1}", note[0], NOTE)
        put(a, f"G{top + 2}", note[1], NOTE)
        put(a, f"G{top + 3}", note[2], NOTE)
        return r

    g_sel = scen_block(25, "Revenue growth", GROWTH, PCT, [
        "Growth fades quickly; Springboard targets missed",
        "FY27 = consensus ($23.6bn); reaches ~$33bn by FY30, in line with the $35bn high-confidence run rate by end-2030",
        "Tracks the internal Springboard plan: $30bn run rate by end-2028, $40bn by end-2030",
    ])
    m_sel = scen_block(31, "EBIT margin", MARGIN, PCT, [
        "Stays near LTM GAAP operating margin (15.6%)",
        "Converges to management's 'at or above 20%' operating margin target",
        "Operating leverage on the internal plan; above the 20%+ target",
    ])
    section(a, 37, "Reinvestment (all scenarios)", 7)
    year_row(a, 37, YEARS_PROJ)
    put(a, "A38", "D&A, % of revenue")
    put(a, "A39", "Capex, % of revenue")
    for i in range(5):
        col = chr(66 + i)
        put(a, f"{col}38", DA_PCT[i], BLUE, PCT)
        put(a, f"{col}39", CAPEX_PCT[i], BLUE, PCT)
    put(a, "G38", "FY2025: 8.6%; falls as the revenue base grows faster than the asset base", NOTE)
    put(a, "G39", "LTM: 9.0% (capacity build-out); stays above D&A so the business keeps growing", NOTE)
    assert (g_sel, m_sel) == (29, 35)

    # ======================= WACC =======================
    w = wb.create_sheet("WACC")
    head(w, "Weighted Average Cost of Capital", "CAPM cost of equity; market-value weights.",
         [34, 12, 80])
    section(w, 4, "Cost of equity", 3)
    put(w, "A5", "Risk-free rate (10-yr US Treasury)")
    put(w, "B5", 0.05, BLUE, PCT)
    put(w, "C5", "10-yr UST traded ~4.97-5.13% in Oct-Nov 2026 (Trading Economics, Dow Jones)", NOTE)
    put(w, "A6", "Levered beta")
    put(w, "B6", 1.25, BLUE, '0.00')
    put(w, "C6", "Average of published 5-yr betas: 1.12 (StockAnalysis), 1.23, 1.30 (CNBC), 1.33 (Motley Fool)", NOTE)
    put(w, "A7", "Equity risk premium")
    put(w, "B7", 0.0425, BLUE, PCT)
    put(w, "C7", "Damodaran implied US ERP at start of 2026: 4.23%", NOTE)
    put(w, "A8", "Cost of equity", BOLD)
    put(w, "B8", "=B5+B6*B7", BOLD, PCT)

    section(w, 10, "Cost of debt", 3)
    put(w, "A11", "Pre-tax cost of debt")
    put(w, "B11", 0.06, BLUE, PCT)
    put(w, "C11", "Risk-free + ~100bp investment-grade spread. Book rate is lower (~3.8% = $357mm interest / $9.4bn debt) "
                  "because of older fixed coupons", NOTE)
    put(w, "A12", "Tax rate")
    put(w, "B12", "=Assumptions!B18", GREEN, PCT)
    put(w, "A13", "After-tax cost of debt", BOLD)
    put(w, "B13", "=B11*(1-B12)", BOLD, PCT)

    section(w, 15, "Capital structure (market values, $mm)", 3)
    put(w, "A16", "Equity (market cap)")
    put(w, "B16", "=Assumptions!B10", GREEN, USD)
    put(w, "A17", "Debt")
    put(w, "B17", "=Assumptions!B7", GREEN, USD)
    put(w, "A18", "Equity / total capital")
    put(w, "B18", "=B16/(B16+B17)", BLACK, PCT)
    put(w, "A19", "Debt / total capital")
    put(w, "B19", "=B17/(B16+B17)", BLACK, PCT)
    put(w, "A21", "WACC", BOLD)
    put(w, "B21", "=B18*B8+B19*B13", BOLD, PCT, YELLOW)

    # ======================= Historicals =======================
    h = wb.create_sheet("Historicals")
    head(h, "Historical Financials", "$ in millions. " + HIST_SRC, [30, 11, 11, 11, 11, 11, 12])
    year_row(h, 4, YEARS_HIST)
    layout = [  # row, label, key or formula template, fmt, is_input
        (5, "Revenue", "Revenue", USD, True),
        (6, "  Growth", "={c}5/{p}5-1", PCT, False),
        (7, "Operating income (EBIT)", "Operating income", USD, True),
        (8, "  EBIT margin", "={c}7/{c}5", PCT, False),
        (9, "D&A", "D&A", USD, True),
        (10, "EBITDA", "={c}7+{c}9", USD, False),
        (11, "  EBITDA margin", "={c}10/{c}5", PCT, False),
        (12, "  D&A, % of revenue", "={c}9/{c}5", PCT, False),
        (14, "Operating cash flow", "Operating cash flow", USD, True),
        (15, "Capex", "Capex", USD, True),
        (16, "  Capex, % of revenue", "={c}15/{c}5", PCT, False),
        (17, "Free cash flow (OCF - capex)", "={c}14-{c}15", USD, False),
        (19, "Receivables", "Receivables", USD, True),
        (20, "Inventory", "Inventory", USD, True),
        (21, "Accounts payable", "Accounts payable", USD, True),
        (22, "Net working capital", "={c}19+{c}20-{c}21", USD, False),
        (23, "  NWC, % of revenue", "={c}22/{c}5", PCT, False),
        (25, "Effective tax rate", "Effective tax rate", PCT, True),
    ]
    for r, label, src, fmt, is_in in layout:
        put(h, f"A{r}", label, BOLD if not label.startswith("  ") else BLACK)
        for i in range(6):
            col = chr(66 + i)
            if is_in:
                v = HIST[src][i]
                if v is None:
                    continue
                put(h, f"{col}{r}", v, BLUE, fmt)
            else:
                if "{p}" in src and i == 0:
                    continue
                put(h, f"{col}{r}", src.format(c=col, p=chr(65 + i)), BLACK, fmt)
    put(h, "A27", "LTM growth is vs. FY2025 full year, so it is not like-for-like.", NOTE)
    put(h, "A28", "Operating income is GAAP. Management's 'core' operating margin (20.2% in Q4 2025, 20.9% in Q2 2026) "
                  "excludes items such as restructuring and FX.", NOTE)

    # ======================= DCF =======================
    d = wb.create_sheet("DCF")
    head(d, "Discounted Cash Flow", "$ in millions except per-share data. Mid-year discounting from 31-Dec-2026.",
         [36, 13, 13, 13, 13, 13, 13])
    year_row(d, 4, ["FY2026E"] + YEARS_PROJ)
    put(d, "A5", "Revenue", BOLD)
    put(d, "B5", "=Assumptions!B22", GREEN, USD)
    put(d, "A6", "  Growth")
    put(d, "B6", "=B5/Historicals!F5-1", GREEN, PCT)
    lines = [
        (7, "EBIT", "={c}5*Assumptions!{a}35", USD),
        (8, "  EBIT margin", "={c}7/{c}5", PCT),
        (9, "Less: taxes on EBIT", "=-{c}7*Assumptions!$B$18", USD),
        (10, "NOPAT", "={c}7+{c}9", USD),
        (11, "Plus: D&A", "={c}5*Assumptions!{a}38", USD),
        (12, "Less: capex", "=-{c}5*Assumptions!{a}39", USD),
        (13, "Less: increase in NWC", "=-({c}5-{p}5)*Assumptions!$B$19", USD),
        (14, "Unlevered free cash flow", "={c}10+{c}11+{c}12+{c}13", USD),
        (15, "Memo: EBITDA", "={c}7+{c}11", USD),
        (17, "Discount period (mid-year)", None, '0.0'),
        (18, "Discount factor", "=1/(1+WACC!$B$21)^{c}17", FAC),
        (19, "PV of unlevered FCF", "={c}14*{c}18", USD),
    ]
    for i in range(5):
        c, p, acol = chr(67 + i), chr(66 + i), chr(66 + i)
        put(d, f"{c}5", f"={p}5*(1+Assumptions!{acol}29)", BLACK, USD)
        put(d, f"{c}6", f"={c}5/{p}5-1", BLACK, PCT)
        for r, label, tmpl, fmt in lines:
            if r == 17:
                v = 0.5 if i == 0 else f"={p}17+1"
                put(d, f"{c}17", v, BLUE if i == 0 else BLACK, fmt)
                continue
            uses_link = "Assumptions!" in tmpl and "$B$" not in tmpl
            put(d, f"{c}{r}", tmpl.format(c=c, p=p, a=acol), BLACK, fmt)
    for r, label, _, _ in lines:
        bold = label in ("NOPAT", "Unlevered free cash flow", "PV of unlevered FCF")
        put(d, f"A{r}", label, BOLD if bold else BLACK)
        if bold:
            for col in "BCDEFG":
                d[f"{col}{r}"].font = Font(name=F, size=10, bold=True)
    for col in "CDEFG":
        d[f"{col}14"].border = TOP

    # valuation
    section(d, 21, "Valuation", 7)
    put(d, "B21", "Perpetuity growth", SECTION)
    put(d, "C21", "Exit multiple", SECTION)
    for col in "BC":
        d[f"{col}21"].alignment = Alignment(horizontal="right")
    val = [
        (22, "Sum of PV of FCF (FY27-FY31)", "=SUM($C$19:$G$19)", "=SUM($C$19:$G$19)", USD),
        (23, "Terminal value (end of FY2031)",
         "=G14*(1+Assumptions!B20)/(WACC!B21-Assumptions!B20)", "=G15*Assumptions!B21", USD),
        (24, "Discount factor (end of year 5)", "=1/(1+WACC!$B$21)^5", "=1/(1+WACC!$B$21)^5", FAC),
        (25, "PV of terminal value", "=B23*B24", "=C23*C24", USD),
        (26, "Enterprise value", "=B22+B25", "=C22+C25", USD),
        (27, "Less: net debt", "=-Assumptions!$B$11", "=-Assumptions!$B$11", USD),
        (28, "Less: minority interest", "=-Assumptions!$B$9", "=-Assumptions!$B$9", USD),
        (29, "Equity value", "=SUM(B26:B28)", "=SUM(C26:C28)", USD),
        (30, "Shares outstanding (mm)", "=Assumptions!$B$6", "=Assumptions!$B$6", NUM),
        (31, "Implied share price ($)", "=B29/B30", "=C29/C30", PX),
        (32, "Upside / (downside) vs current", "=B31/Assumptions!$B$5-1", "=C31/Assumptions!$B$5-1", PCT),
        (34, "Terminal value as % of EV", "=B25/B26", "=C25/C26", PCT),
        (35, "Implied exit EV/EBITDA | implied perpetuity growth",
         "=B23/G15", "=(C23*WACC!B21-G14)/(C23+G14)", None),
    ]
    for r, label, fb, fc, fmt in val:
        key = r in (26, 29, 31)
        put(d, f"A{r}", label, BOLD if key else BLACK)
        for col, f in (("B", fb), ("C", fc)):
            green = "Assumptions!$B$" in f
            put(d, f"{col}{r}", f, GREEN if green else BLACK, fmt, KEY if r == 31 else None, bold=key)
    d["B35"].number_format = X
    d["C35"].number_format = PCT
    put(d, "A37", "Blended implied share price (50/50)", BOLD)
    put(d, "B37", "=AVERAGE(B31:C31)", BOLD, PX, YELLOW)
    put(d, "A38", "Upside / (downside) vs current")
    put(d, "B38", "=B37/Assumptions!B5-1", GREEN, PCT)

    section(d, 40, "Reverse DCF: what is the current share price pricing in?", 7)
    rev = [
        (41, "Market enterprise value (market cap + net debt + minority)",
         "=Assumptions!B10+Assumptions!B11+Assumptions!B9", USD, GREEN),
        (42, "Less: PV of explicit-period FCF", "=-B22", USD, BLACK),
        (43, "Required PV of terminal value", "=B41+B42", USD, BLACK),
        (44, "Required terminal value (end of FY2031)", "=B43*(1+WACC!B21)^5", USD, BLACK),
        (45, "Implied perpetuity growth rate", "=(B44*WACC!B21-G14)/(B44+G14)", PCT, BLACK),
        (46, "Implied exit EV/EBITDA multiple", "=B44/G15", X, BLACK),
    ]
    for r, label, f, fmt, font in rev:
        put(d, f"A{r}", label, BOLD if r in (45, 46) else BLACK)
        put(d, f"B{r}", f, font, fmt, KEY if r in (45, 46) else None, bold=r in (45, 46))
    put(d, "A47", "Holding the active scenario's FY27-31 cash flows and WACC fixed, this is the terminal "
                  "growth or exit multiple that makes the DCF equal today's share price.", NOTE)

    # ======================= Sensitivity =======================
    s = wb.create_sheet("Sensitivity")
    head(s, "Sensitivity Analysis", "Implied share price ($) for the active scenario. Centre cell = base inputs.",
         [24, 12, 12, 12, 12, 12, 4])
    pv = "SUMPRODUCT(DCF!$C$14:$G$14/(1+{w})^DCF!$C$17:$G$17)"
    bridge = "-Assumptions!$B$11-Assumptions!$B$9)/Assumptions!$B$6"
    steps = [-0.01, -0.005, 0, 0.005, 0.01]

    def table(top, title, col_label, col_vals, col_fmt, tv):
        section(s, top, title, 6)
        put(s, f"A{top + 1}", f"WACC  ↓   |   {col_label}  →", BOLD)
        for j, cv in enumerate(col_vals):
            col = chr(66 + j)
            put(s, f"{col}{top + 1}", cv, BOLD, col_fmt, KEY)
        for i, st in enumerate(steps):
            r = top + 2 + i
            put(s, f"A{r}", f"=WACC!$B$21+({st})", BOLD, PCT, KEY)
            for j in range(5):
                col = chr(66 + j)
                wref, cref = f"$A{r}", f"{col}${top + 1}"
                f = "=(" + pv.format(w=wref) + "+" + tv.format(w=wref, x=cref) + bridge
                c = put(s, f"{col}{r}", f, BLACK, PX)
                if i == 2 and j == 2:
                    c.fill = YELLOW
                    c.font = BOLD

    table(4, "Perpetuity growth method: WACC vs terminal growth", "Terminal growth",
          [f"=Assumptions!$B$20+({x})" for x in steps], PCT,
          "DCF!$G$14*(1+{x})/({w}-{x})/(1+{w})^5")
    table(12, "Exit multiple method: WACC vs exit EV/EBITDA", "Exit multiple",
          [f"=Assumptions!$B$21+({x})" for x in (-4, -2, 0, 2, 4)], X,
          "DCF!$G$15*{x}/(1+{w})^5")
    put(s, "A20", "Each cell recalculates the full DCF (PV of FY27-31 FCF + PV of terminal value - net debt - "
                  "minority interest) / shares at that WACC and terminal assumption.", NOTE)
    put(s, "A21", "Current share price:", BOLD)
    put(s, "B21", "=Assumptions!B5", GREEN, PX)

    # ======================= Summary (filled last) =======================
    head(sm, "Corning Inc. (NYSE: GLW) - DCF Valuation Summary",
         "Five-year unlevered FCF DCF. $ in millions except per-share data. All figures link to the model tabs.",
         [40, 16, 16, 16, 4, 4, 4])
    section(sm, 4, "Key outputs", 4)
    out = [
        (5, "Active scenario", "=Assumptions!B15", None),
        (6, "Current share price ($)", "=Assumptions!B5", PX),
        (7, "WACC", "=WACC!B21", PCT),
        (8, "Terminal growth | exit multiple", "=Assumptions!B20", PCT),
        (10, "Implied price: perpetuity growth ($)", "=DCF!B31", PX),
        (11, "Implied price: exit multiple ($)", "=DCF!C31", PX),
        (12, "Implied price: blended ($)", "=DCF!B37", PX),
        (13, "Upside / (downside) vs current (blended)", "=DCF!B38", PCT),
        (15, "Enterprise value, blended ($mm)", "=AVERAGE(DCF!B26:C26)", USD),
        (16, "Terminal value as % of EV (perpetuity)", "=DCF!B34", PCT),
        (17, "Market-implied perpetuity growth", "=DCF!B45", PCT),
        (18, "Market-implied exit EV/EBITDA", "=DCF!B46", X),
    ]
    for r, label, f, fmt in out:
        key = r in (12, 13)
        put(sm, f"A{r}", label, BOLD if key else BLACK)
        put(sm, f"B{r}", f, BOLD_GREEN if key else GREEN, fmt, YELLOW if r == 12 else None)
    put(sm, "C8", "=Assumptions!B21", GREEN, X)

    section(sm, 20, "Chart data", 4)
    chart_rows = [(21, "Current price", "=Assumptions!B5"), (22, "DCF: perpetuity growth", "=DCF!B31"),
                  (23, "DCF: exit multiple", "=DCF!C31"), (24, "DCF: blended", "=DCF!B37")]
    put(sm, "B20", "Price ($)", SECTION)
    for r, label, f in chart_rows:
        put(sm, f"A{r}", label)
        put(sm, f"B{r}", f, GREEN, PX)

    ch = BarChart()
    ch.type = "col"
    ch.title = "Implied share price vs current ($)"
    ch.add_data(Reference(sm, min_col=2, min_row=20, max_row=24), titles_from_data=True)
    ch.set_categories(Reference(sm, min_col=1, min_row=21, max_row=24))
    ch.legend = None
    ch.height, ch.width = 7.5, 16
    ch.roundedCorners = False
    ch.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.numFmt = "$#,##0"
    sm.add_chart(ch, "A26")
    put(sm, "A42", "To switch scenario: Assumptions!B14 (1 = Bear, 2 = Base, 3 = Bull). "
                   "Educational project; not investment advice.", NOTE)

    for ws in wb.worksheets:
        ws.freeze_panes = None
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    build()
