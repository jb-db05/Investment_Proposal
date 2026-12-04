import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
H = json.load(open(sys.argv[1]))["holdings"]
OUT = sys.argv[2]
EUROPE = ("Eurozone", "Switzerland", "UK")
EQ = lambda h: h["asset_class"] == "Equities"
SEG = [
    ("US equities", "S&P 500", -6.4, lambda h: EQ(h) and h["region"] == "US"),
    ("European equities", "Stoxx 600", -0.2, lambda h: EQ(h) and h["region"] in ("Eurozone", "UK")),
    ("Swiss equities", "SPI", 1.1, lambda h: EQ(h) and h["region"] == "Switzerland"),
    ("All equities", "MSCI AC World", -5.8, EQ),
    ("Technology equities", "Nasdaq 100", -9.4, lambda h: (EQ(h) and h["sector"] == "Information technology") or "GOOGL-MSFT-AMZN" in h["desc"]),
    ("Gold", "Gold", -11.45, lambda h: h["sub"] == "Gold (physical)"),
    ("Silver", "Silver", -24.58, lambda h: "XAG" in h["desc"]),
    ("Private equity", "—", None, lambda h: h["asset_class"] == "Private assets"),
]
REGION = {"Eurozone": "Europe ex-UK & CH", "UK": "United Kingdom", "Switzerland": "Switzerland", "US": "United States",
          "Global": "Global / multi-region", "EM": "Emerging markets", "Commodities (no region)": "—"}
NAVY = "202945"; GOLDF = "FFC545"; BLUE = "1E6FB5"; LIGHT = "F4F5F8"
hdr_font = Font(bold=True, color=NAVY, name="Arial", size=10)
body = Font(name="Arial", size=10, color=NAVY)
thin = Side(style="thin", color="D0D3DA")

wb = Workbook()
# ---------------- holdings sheet
ws = wb.active; ws.title = "Holdings by segment"
cols = ["Segment (blue bar)", "Holding", "ISIN", "Asset class", "Region", "Sector", "Currency",
        "Value (EUR)", "Weight (%)", "Perf. 23 Oct–22 Nov (EUR, %)", "Start weight (calc.)"]
ws.append(cols)
for c in range(1, len(cols) + 1):
    cell = ws.cell(row=1, column=c); cell.font = hdr_font
    cell.fill = PatternFill("solid", fgColor=GOLDF); cell.alignment = Alignment(wrap_text=True, vertical="center")
r = 2
ranges = {}
def ok(h):
    return h["perf_eur"] is not None and not (h["is_account"] and h["ccy"] not in ("XAG", "XPT"))
for name, idx, mkt, f in SEG:
    first = r
    for h in sorted([h for h in H if f(h) and ok(h)], key=lambda h: -h["weight"]):
        ws.append([name, h["desc"], h["isin"] or "", h["asset_class"], REGION.get(h["region"], h["region"]), h["sector"], h["ccy"],
                   round(h["value_eur"], 2), round(h["weight"], 4), round(h["perf_eur"], 4), None])
        ws.cell(row=r, column=11).value = f"=I{r}/(1+J{r}/100)"
        r += 1
    ranges[name] = (first, r - 1)
for row in ws.iter_rows(min_row=2, max_row=r - 1):
    for cell in row:
        cell.font = body; cell.border = Border(bottom=thin)
    row[7].number_format = "#,##0"; row[8].number_format = "0.00"; row[9].number_format = "0.00;[Red]-0.00"; row[10].number_format = "0.0000"
widths = [20, 40, 15, 20, 22, 24, 9, 14, 11, 16, 14]
for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:K{r-1}"

# ---------------- summary sheet
ss = wb.create_sheet("Summary", 0)
ss.append(["Segment (blue bar)", "Market benchmark", "Market perf. (%)", "Your perf. (%)", "Weight in portfolio (%)", "Holdings"])
for c in range(1, 7):
    cell = ss.cell(row=1, column=c); cell.font = hdr_font
    cell.fill = PatternFill("solid", fgColor=GOLDF); cell.alignment = Alignment(wrap_text=True, vertical="center")
sh = "'Holdings by segment'"
for i, (name, idx, mkt, f) in enumerate(SEG, start=2):
    a, b = ranges[name]
    ss.cell(row=i, column=1, value=name)
    ss.cell(row=i, column=2, value=idx)
    ss.cell(row=i, column=3, value=mkt)
    ss.cell(row=i, column=4, value=f"=(SUM({sh}!I{a}:I{b})/SUM({sh}!K{a}:K{b})-1)*100")
    ss.cell(row=i, column=5, value=f"=SUM({sh}!I{a}:I{b})")
    ss.cell(row=i, column=6, value=f"=COUNTA({sh}!B{a}:B{b})")
    for c in range(1, 7):
        ss.cell(row=i, column=c).font = Font(name="Arial", size=10, color=BLUE if c == 4 else NAVY, bold=(c == 4))
        ss.cell(row=i, column=c).border = Border(bottom=thin)
    ss.cell(row=i, column=3).number_format = "+0.00;-0.00"; ss.cell(row=i, column=4).number_format = "+0.00;-0.00"
    ss.cell(row=i, column=5).number_format = "0.00"
n = len(SEG) + 3
notes = [
    "Period: 23 Oct – 22 Nov 2026 statement (last IC to the 20 Nov close). Your performance in EUR, time-weighted, as reported by the custodian.",
    "Segment return = sum of current weights / sum of start weights − 1, where start weight = weight / (1 + perf). Same method as in the presentation.",
    "Market performance: index data from the Syz Research Forum (23 Nov 2026), in local currency or USD; gold and silver as provided by the RM.",
    "Region and sector are assigned by Syz at issuer / fund-mandate level (the custodian file has no sector field).",
    "A holding can appear in more than one segment (e.g. 'All equities' and its region or sector). Only equity holdings and equity-linked notes are compared with equity indices.",
    "Private equity: NAVs unchanged over the period (0% in local currency); the EUR gain reflects the USD move.",
]
for j, t in enumerate(notes):
    c = ss.cell(row=n + j, column=1, value=t); c.font = Font(name="Arial", size=9, italic=True, color="7A8090")
for i, w in enumerate([22, 18, 15, 14, 17, 10], 1): ss.column_dimensions[get_column_letter(i)].width = w
ss.freeze_panes = "A2"
wb.save(OUT)
print("saved", OUT, {k: v for k, v in ranges.items()})
