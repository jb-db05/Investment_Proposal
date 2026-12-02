import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
A = json.load(open(sys.argv[1])); H = A["holdings"]; OUT = sys.argv[2]
BASE = A.get("base_ccy") or "EUR"
REGION = {"Eurozone": "Europe ex-UK & CH", "UK": "United Kingdom", "Switzerland": "Switzerland", "US": "United States",
          "Global": "Global / multi-region", "EM": "Emerging markets", "Commodities (no region)": "—"}
NAVY = "202945"; GOLDF = "FFC545"
hdr = Font(bold=True, color=NAVY, name="Arial", size=10); body = Font(name="Arial", size=10, color=NAVY)
note = Font(name="Arial", size=9, italic=True, color="7A8090"); thin = Side(style="thin", color="D0D3DA")
def header_row(ws, cols):
    ws.append(cols)
    for c in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=c); cell.font = hdr
        cell.fill = PatternFill("solid", fgColor=GOLDF); cell.alignment = Alignment(wrap_text=True, vertical="center")
def style(ws, last, fmts):
    for row in ws.iter_rows(min_row=2, max_row=last):
        for cell in row: cell.font = body; cell.border = Border(bottom=thin)
        for col, f in fmts.items(): row[col].number_format = f
def widths(ws, w):
    for i, x in enumerate(w, 1): ws.column_dimensions[get_column_letter(i)].width = x

wb = Workbook()
# ---- equities by sector
we = wb.active; we.title = "Equities by sector"
header_row(we, ["Sector", "Holding", "ISIN", "Region", "Type", "Currency", f"Value ({BASE})", "Weight in portfolio (%)", "Weight in equity sleeve (%)"])
eq = sorted([h for h in H if h["asset_class"] == "Equities"], key=lambda h: (h["sector"], -h["weight"]))
last = len(eq) + 1
for i, h in enumerate(eq, start=2):
    fund = any(k in h["desc"] for k in ("ETF", "FUND", " FD", "SICAV", "CAP", "INC", "DIST", " A1", " A2", "CHFP", "EUR", "WINNERS"))
    we.append([h["sector"], h["desc"], h["isin"] or "", REGION.get(h["region"], h["region"]),
               "Fund / ETF / note" if fund else "Single stock", h["ccy"], round(h["value_eur"], 2), round(h["weight"], 4), None])
    we.cell(row=i, column=9).value = f"=H{i}/SUM($H$2:$H${last})*100"
style(we, last, {6: "#,##0", 7: "0.00", 8: "0.00"})
widths(we, [24, 34, 15, 22, 18, 9, 14, 13, 13]); we.freeze_panes = "A2"; we.auto_filter.ref = f"A1:I{last}"

# ---- themes
wt = wb.create_sheet("Themes")
header_row(wt, ["Theme", "Holding", "ISIN", "Asset class", "Region", "Currency", f"Value ({BASE})", "Weight in portfolio (%)"])
th = sorted([h for h in H if h["theme"]], key=lambda h: ({"Defence": 0, "AI": 1, "Energy": 2}[h["theme"]], -h["weight"]))
tlast = len(th) + 1
for h in th:
    wt.append([{"AI": "AI / mega-cap tech"}.get(h["theme"], h["theme"]), h["desc"], h["isin"] or "", h["asset_class"],
               REGION.get(h["region"], h["region"]), h["ccy"], round(h["value_eur"], 2), round(h["weight"], 4)])
style(wt, tlast, {6: "#,##0", 7: "0.00"})
widths(wt, [20, 40, 15, 20, 22, 9, 14, 13]); wt.freeze_panes = "A2"; wt.auto_filter.ref = f"A1:H{tlast}"

# ---- summary
ss = wb.create_sheet("Summary", 0)
header_row(ss, ["Equity sleeve by sector (slide 6)", "% of equity sleeve", "% of portfolio", "Holdings"])
sectors = sorted(set(h["sector"] for h in eq), key=lambda s: -sum(h["weight"] for h in eq if h["sector"] == s))
r = 2
for sec in sectors:
    ss.cell(row=r, column=1, value=sec)
    ss.cell(row=r, column=2, value=f"=SUMIF('Equities by sector'!$A$2:$A${last},A{r},'Equities by sector'!$I$2:$I${last})")
    ss.cell(row=r, column=3, value=f"=SUMIF('Equities by sector'!$A$2:$A${last},A{r},'Equities by sector'!$H$2:$H${last})")
    ss.cell(row=r, column=4, value=f"=COUNTIF('Equities by sector'!$A$2:$A${last},A{r})")
    r += 1
ss.cell(row=r, column=1, value="Total equities")
ss.cell(row=r, column=2, value=f"=SUM(B2:B{r-1})"); ss.cell(row=r, column=3, value=f"=SUM(C2:C{r-1})"); ss.cell(row=r, column=4, value=f"=SUM(D2:D{r-1})")
tot_row = r
r += 2
for c, t in enumerate(["Thematic exposure (slide 6)", "% of portfolio", "", "Holdings"], 1):
    cell = ss.cell(row=r, column=c, value=t or None); cell.font = hdr; cell.fill = PatternFill("solid", fgColor=GOLDF)
th_hdr = r; r += 1
for t in ["Defence", "AI / mega-cap tech", "Energy"]:
    ss.cell(row=r, column=1, value=t)
    ss.cell(row=r, column=2, value=f"=SUMIF(Themes!$A$2:$A${tlast},A{r},Themes!$H$2:$H${tlast})")
    ss.cell(row=r, column=4, value=f"=COUNTIF(Themes!$A$2:$A${tlast},A{r})")
    r += 1
for row in ss.iter_rows(min_row=2, max_row=r - 1):
    for cell in row:
        if cell.row != th_hdr: cell.font = Font(name="Arial", size=10, color=NAVY, bold=(cell.row == tot_row)); cell.border = Border(bottom=thin)
    if row[0].row != th_hdr: row[1].number_format = "0.0"; row[2].number_format = "0.00"
r += 1
for t in ["Statement: 27 Nov 2026. Weights as reported by the custodian.",
          "Sector, region and theme are assigned by Syz at issuer / fund-mandate level (the custodian file has no sector field).",
          "'Diversified' = broad equity funds (Swiss income, EU high dividend, EU mid-caps, US small caps).",
          "BGF World Mining, VanEck Gold Miners and WisdomTree M&R Earths are classified as commodities (client instruction), not equities.",
          "Themes cover the whole portfolio: AI includes the Meta and Amazon bonds and the Google/Microsoft/Amazon and Microsoft notes; Energy is the PKN Orlen bond."]:
    ss.cell(row=r, column=1, value=t).font = note; r += 1
widths(ss, [34, 18, 15, 10]); ss.freeze_panes = "A2"
wb.save(OUT); print("saved", OUT, len(eq), "equities;", len(th), "theme lines")
