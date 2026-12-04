#!/usr/bin/env python3
"""Classification workbook: every holding with the classification used for the deck's charts, plus the chart
data rebuilt from it with live formulas (change a holding's region/sector/class and the totals follow).

Usage: export_classifications.py <analysis.json> "<Classifications - client - date.xlsx>"
Produce it for every review (RM request, 3 Dec 2026) and recalc it with the xlsx skill's recalc.py.
"""
import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

A = json.load(open(sys.argv[1], encoding="utf-8")); OUT = sys.argv[2]
H = A["holdings"]; BASE = A.get("base_ccy") or "EUR"
REG = {"Eurozone": "Europe ex-UK & CH", "Commodities (no region)": "Gold & commodities (no region)",
       "Global": "Global / multi-region", "EM": "Emerging markets", "Europe": "Europe (incl. UK & CH)"}
NAVY, GOLDF, LIGHT = "202945", "FFC545", "F4F5F8"
hdr = Font(bold=True, color=NAVY, name="Arial", size=10); body = Font(name="Arial", size=10, color=NAVY)
bold = Font(name="Arial", size=10, color=NAVY, bold=True); note = Font(name="Arial", size=9, italic=True, color="7A8090")
thin = Side(style="thin", color="D0D3DA")

wb = Workbook()
ws = wb.active; ws.title = "Holdings"
cols = ["Holding (statement)", "Name in deck", "ISIN", "Statement section", "Asset class (deck)", "Asset-class source",
        "Region", "Region (deck label)", "Sector", "Theme", "Commodity sub-class", "Currency",
        f"Value ({BASE})", "Weight in portfolio (%)", f"TW perf. ({BASE}, %)", "Classification source", "Note",
        "Contribution to YTD (% points)"]
ws.append(cols)
for c in ws[1]:
    c.font = hdr; c.fill = PatternFill("solid", fgColor=GOLDF); c.alignment = Alignment(wrap_text=True, vertical="center")
order = ["Cash & money market", "Fixed income", "Equities", "Structured products", "Hedge funds", "Private assets",
         "Commodities", "Multi-asset", "Digital assets"]
H = sorted(H, key=lambda h: (order.index(h["asset_class"]) if h["asset_class"] in order else 99, -h["weight"]))
ok = lambda h: h["perf_eur"] is not None and h["asset_class"] != "Derivatives" and not (h["is_account"] and h["ccy"] not in ("XAU", "XAG", "XPT"))
_st = lambda h: h.get("start_weight") or h["weight"] / (1 + h["perf_eur"] / 100)
_sw = sum(_st(h) if ok(h) else h["weight"] for h in H)
contrib = lambda h: round(_st(h) * h["perf_eur"] / _sw, 3) if ok(h) and (h["value_eur"] > 1000 or h.get("written_off")) else None
for h in H:
    ws.append([h["desc"], h.get("short_name") or "", h["isin"] or "", h["section"], h["asset_class"], h.get("ac_source", ""),
               h["region"], REG.get(h["region"], h["region"]), h["sector"], h["theme"] or "", h["sub"] or "", h["ccy"],
               round(h["value_eur"], 2), round(h["weight"], 4),
               None if h["perf_eur"] is None else round(h["perf_eur"], 2), h.get("class_source", ""), h.get("class_note", ""), contrib(h)])
n = len(H) + 1
for row in ws.iter_rows(min_row=2, max_row=n):
    for c in row: c.font = body; c.border = Border(bottom=thin)
    row[12].number_format = "#,##0"; row[13].number_format = "0.00"; row[14].number_format = "+0.00;-0.00;0.00"
    row[17].number_format = "+0.000;-0.000;0.000"
ws.append([])
ws.append(["Total", None, None, None, None, None, None, None, None, None, None, None,
           f"=SUM(M2:M{n})", f"=SUM(N2:N{n})"])
for c in ws[n + 2]: c.font = bold
ws[f"M{n+2}"].number_format = "#,##0"; ws[f"N{n+2}"].number_format = "0.00"
for i, w in enumerate([38, 34, 15, 22, 20, 26, 22, 26, 24, 10, 24, 9, 14, 12, 12, 40, 50, 14], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = "B2"; ws.auto_filter.ref = f"A1:R{n}"

# ---- chart data with live formulas
cd = wb.create_sheet("Chart data")
R = f"$2:${n}"
rng = lambda col: f"Holdings!${col}$2:${col}${n}"
W_, AC, RG, SC, TH, SUB, CY = rng("N"), rng("E"), rng("G"), rng("I"), rng("J"), rng("K"), rng("L")
r = 1
def block(title, header, keys, formula, label=lambda k: k, pct_note=""):
    global r
    cd.cell(row=r, column=1, value=title).font = Font(name="Arial", size=12, bold=True, color=NAVY); r += 1
    if pct_note:
        cd.cell(row=r, column=1, value=pct_note).font = note; r += 1
    for j, t in enumerate(header, 1):
        c = cd.cell(row=r, column=j, value=t); c.font = hdr; c.fill = PatternFill("solid", fgColor=GOLDF)
    r += 1; first = r
    for k in keys:
        cd.cell(row=r, column=1, value=k).font = body
        cd.cell(row=r, column=2, value=label(k)).font = body
        c = cd.cell(row=r, column=3, value="=" + formula(f"$A{r}")); c.font = body; c.number_format = "0.0"
        r += 1
    c = cd.cell(row=r, column=2, value="Total"); c.font = bold
    c = cd.cell(row=r, column=3, value=f"=SUM(C{first}:C{r-1})"); c.font = bold; c.number_format = "0.0"
    r += 2

uniq = lambda key, f=lambda h: True: sorted({h[key] for h in H if f(h) and h[key]}, key=lambda k: -sum(h["weight"] for h in H if h[key] == k and f(h)))
EQ = lambda h: h["asset_class"] == "Equities"
block("Allocation by asset class (slide 4)", ["Asset class", "Label", "% of total portfolio"],
      uniq("asset_class"), lambda a: f"SUMIFS({W_},{AC},{a})")
if any(h["asset_class"] == "Commodities" for h in H):
    block("Inside the commodities sleeve (slide 4)", ["Sub-class", "Label", "% of total portfolio"],
          uniq("sub", lambda h: h["asset_class"] == "Commodities"), lambda a: f'SUMIFS({W_},{AC},"Commodities",{SUB},{a})')
block("Whole portfolio by region (slide 5)", ["Region", "Label in deck", "% of total portfolio"],
      uniq("region"), lambda a: f"SUMIFS({W_},{RG},{a})", lambda k: REG.get(k, k))
block("Equity sleeve by region (slide 5)", ["Region", "Label in deck", "% of equities"],
      uniq("region", EQ), lambda a: f'SUMIFS({W_},{AC},"Equities",{RG},{a})/SUMIFS({W_},{AC},"Equities")*100', lambda k: REG.get(k, k))
block("Currency exposure (slide 5)", ["Currency", "Label", "% of total portfolio"],
      uniq("ccy"), lambda a: f"SUMIFS({W_},{CY},{a})",
      pct_note="The deck shows currencies under 2% and metal accounts (XAG, XAU…) together as 'Other'.")
block("Equity sleeve by sector (slide 6)", ["Sector", "Label", "% of equities"],
      uniq("sector", EQ), lambda a: f'SUMIFS({W_},{AC},"Equities",{SC},{a})/SUMIFS({W_},{AC},"Equities")*100')
if any(h["theme"] for h in H):
    block("Thematic exposure (slide 6)", ["Theme", "Label", "% of total portfolio"],
          uniq("theme"), lambda a: f"SUMIFS({W_},{TH},{a})")
for i, w in enumerate([30, 32, 20], 1):
    cd.column_dimensions[get_column_letter(i)].width = w

rd = wb.create_sheet("Read me")
for line in [f"Classification workbook – statement in {BASE}, {len(H)} positions with a weight above zero.",
             "Holdings: one row per position with the class, region, sector and theme used in the deck.",
             "Asset class comes from the statement's own sections unless a client override is shown.",
             "Region / sector / theme come from the shared classification list (ISIN first, then a description match).",
             "The custodian file has no sector field: list-based classifications are judgement calls – check them.",
             "Chart data: the deck's charts recomputed with formulas from the Holdings sheet."]:
    rd.append([line])
rd.column_dimensions["A"].width = 110
wb.save(OUT); print("saved", OUT, len(H), "holdings")
