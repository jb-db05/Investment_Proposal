#!/usr/bin/env python3
"""Build a client Year-End Portfolio Review deck on the Syz template.

Usage:
  build_review.py --analysis analysis.json --profile clients/<client>.json -o "Year-End Portfolio Review.pptx"
                  [--template <template.pptx>] [--outlook references/outlook_2027H1.json]

Slides: cover, at a glance, portfolio divider, asset class, region & currency, sectors & themes,
results & contributions, best & worst YTD, [optional market-event module: divider + 2 slides],
outlook divider, macro, ten convictions, positioning, final page.
All client-specific wording comes from the profile ({placeholders} are filled from the analysis);
all house-view wording comes from the outlook JSON. Footnotes are intentionally not printed.
"""
import argparse, json, re, sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION

SKILL = Path(__file__).resolve().parents[1]
_parents = Path(__file__).resolve().parents
_candidates = [SKILL / "assets" / "template.pptx"] + \
    ([_parents[4] / "investment-proposal-builder" / "assets" / "template.pptx"] if len(_parents) > 4 else [])
DEFAULT_TEMPLATE = next((c for c in _candidates if c.exists()), _candidates[0])
ap = argparse.ArgumentParser()
ap.add_argument("--analysis", required=True); ap.add_argument("--profile", required=True)
ap.add_argument("-o", "--output", required=True)
ap.add_argument("--template", default=str(DEFAULT_TEMPLATE))
ap.add_argument("--outlook", default=None)
ARGS = ap.parse_args()
A = json.load(open(ARGS.analysis, encoding="utf-8"))
P = json.load(open(ARGS.profile, encoding="utf-8"))
O = json.load(open(ARGS.outlook or (SKILL / "references" / P.get("outlook_file", "outlook_2027H1.json")), encoding="utf-8"))
prs = Presentation(ARGS.template)
OUT = ARGS.output
NAVY = RGBColor(0x20, 0x29, 0x45); GOLD = RGBColor(0xFF, 0xC5, 0x45)
SLATE = RGBColor(0x4B, 0x5F, 0x80); MINT = RGBColor(0x3B, 0xAF, 0x90)
ORANGE = RGBColor(0xFF, 0xA4, 0x00); TIGER = RGBColor(0xFF, 0x6C, 0x0E)
MAUVE = RGBColor(0xAC, 0x5D, 0x85); SKY = RGBColor(0x79, 0xD6, 0xFF)
PEACH = RGBColor(0xE6, 0xA4, 0xAD); GREY = RGBColor(0x7A, 0x80, 0x90)
LIGHT = RGBColor(0xF4, 0xF5, 0xF8); WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xC0, 0x39, 0x2B)
BODY = "Nunito Sans"; BOLD = "Nunito Sans ExtraBold"

AC_COLORS = {"Equities": SKY, "Commodities": MINT, "Private assets": MAUVE, "Fixed income": SLATE,
             "Structured products": PEACH, "Cash & money market": GOLD, "Digital assets": ORANGE,
             "Hedge funds": NAVY, "Multi-asset": GREY, "Derivatives": PEACH}

L = 666000; R = 10026000; W = R - L          # content box
TOTAL = A["total_eur"]
BASE = A.get("base_ccy") or "EUR"   # reference currency of the statement

def eur_m(w):  # weight % -> "<BASE> m" string
    return f"{BASE} {w/100*TOTAL/1e6:,.2f}m"

def pct(v, d=1, sign=False):
    if v is None: return "n/a"
    s = f"{v:+.{d}f}%" if sign else f"{v:.{d}f}%"
    if not sign and 0 < v < 0.05: s = "<0.1%"
    return s

# ------------------------------------------------------------------ helpers
def tb(slide, x, y, w, h, paras, *, fill=None, line=None, anchor=MSO_ANCHOR.TOP, margin=60000, shape=MSO_SHAPE.RECTANGLE):
    """paras: list of (text, size, bold, color[, align]) or str."""
    if fill is None and line is None:
        sh = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    else:
        sh = slide.shapes.add_shape(shape, Emu(x), Emu(y), Emu(w), Emu(h))
        sh.shadow.inherit = False
        if fill is None: sh.fill.background()
        else:
            sh.fill.solid(); sh.fill.fore_color.rgb = fill
        if line is None: sh.line.fill.background()
        else:
            sh.line.color.rgb = line; sh.line.width = Pt(1)
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Emu(margin); tf.margin_top = tf.margin_bottom = Emu(margin // 2)
    first = True
    for p in paras:
        if isinstance(p, str): p = (p, 11, False, NAVY)
        text, size, bold, color = p[:4]
        align = p[4] if len(p) > 4 else PP_ALIGN.LEFT
        para = tf.paragraphs[0] if first else tf.add_paragraph(); first = False
        para.alignment = align
        para.space_after = Pt(3)
        r = para.add_run(); r.text = text
        r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color
        r.font.name = BOLD if bold else BODY
    return sh

def new_slide(title, subtitle=None):
    s = prs.slides.add_slide(prs.slide_layouts[21])  # "Title" layout
    s.shapes.title.text = title
    for ph in list(s.placeholders):
        if ph.placeholder_format.idx == 14:  # never edit subtitle placeholder in place (repo rule)
            ph._element.getparent().remove(ph._element)
    if subtitle:
        tb(s, 665163, 1728947, 9398001, 520000, [(subtitle, 13, False, NAVY)], margin=0)
    return s

def divider(title, sub=None):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = title
    if sub:
        tb(s, 665163, 4600000, 9398001, 600000, [(sub, 16, False, WHITE)], margin=0)
    return s

def header(slide, x, y, w, text):
    tb(slide, x, y, w, 300000, [(text, 13, True, NAVY)], margin=0)

def source(slide, text):
    """Footnotes removed at the user's request (30 Nov 2026)."""
    return None

def kpi(slide, x, y, w, h, value, caption, color=TIGER):
    tb(slide, x, y, w, h, [(value, 20, True, color, PP_ALIGN.CENTER), (caption, 10, False, NAVY, PP_ALIGN.CENTER)],
       fill=WHITE, line=GOLD, anchor=MSO_ANCHOR.MIDDLE)

def card(slide, x, y, w, h, title, lines, accent=ORANGE, title_size=12, body_size=10):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y), Emu(55000), Emu(h))
    bar.fill.solid(); bar.fill.fore_color.rgb = accent; bar.line.fill.background(); bar.shadow.inherit = False
    paras = [(title, title_size, True, NAVY)] + [(("• " + l) if not l.startswith("§") else l[1:], body_size, False, NAVY) for l in lines]
    return tb(slide, x + 55000, y, w - 55000, h, paras, fill=LIGHT, margin=90000)

def table(slide, x, y, w, col_w, rows, *, header_fill=GOLD, size=9, row_h=255000, colors=None, bold_rows=(), aligns=None, fills=None):
    nr, nc = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nr, nc, Emu(x), Emu(y), Emu(w), Emu(row_h * nr))
    t = gt.table
    tblPr = t._tbl.tblPr
    # drop the default table style banding look
    tblPr.set("bandRow", "0"); tblPr.set("firstRow", "0")
    tot = sum(col_w)
    for i, cw in enumerate(col_w): t.columns[i].width = Emu(int(w * cw / tot))
    for ri, row in enumerate(rows):
        t.rows[ri].height = Emu(row_h)
        for ci, val in enumerate(row):
            c = t.cell(ri, ci); c.margin_left = c.margin_right = Emu(50000)
            c.margin_top = c.margin_bottom = Emu(15000); c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if ri == 0: c.fill.fore_color.rgb = header_fill
            elif fills and fills.get(ri): c.fill.fore_color.rgb = fills[ri]
            else: c.fill.fore_color.rgb = WHITE if ri % 2 else LIGHT
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; p.text = ""
            p.font.size = Pt(size); r = p.add_run(); r.text = str(val)
            b = ri == 0 or ri in bold_rows
            r.font.size = Pt(size); r.font.bold = b; r.font.name = BOLD if b else BODY
            col = NAVY
            if colors and ri > 0: col = colors(ri, ci, val) or NAVY
            r.font.color.rgb = col
            if aligns: p.alignment = aligns[ci]
    return gt

def style_chart_text(chart, size=9):
    chart.has_title = False
    chart.font.size = Pt(size); chart.font.name = BODY; chart.font.color.rgb = NAVY

def donut(slide, x, y, w, h, data, colors, hole_label=None):
    cd = CategoryChartData(); cd.categories = list(data.keys()); cd.add_series("w", list(data.values()))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Emu(x), Emu(y), Emu(w), Emu(h), cd)
    ch = gf.chart; ch.has_legend = False; style_chart_text(ch)
    plot = ch.plots[0]
    from lxml import etree
    hs = plot._element.find('{http://schemas.openxmlformats.org/drawingml/2006/chart}holeSize')
    if hs is not None: hs.set('val', '62')
    for i, pt in enumerate(plot.series[0].points):
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = colors[i]
        pt.format.line.color.rgb = WHITE
    if hole_label:
        tb(slide, x + w // 2 - 700000, y + h // 2 - 250000, 1400000, 500000,
           [(hole_label, 11, True, NAVY, PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE, margin=0)
    return ch

def legend(slide, x, y, w, data, colors, size=10, row=270000, fmt=lambda v: pct(v)):
    for i, (k, v) in enumerate(data.items()):
        sq = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y + i * row + 70000), Emu(130000), Emu(130000))
        sq.fill.solid(); sq.fill.fore_color.rgb = colors[i]; sq.line.fill.background(); sq.shadow.inherit = False
        tb(slide, x + 200000, y + i * row, w - 200000 - 800000, row, [(k, size, False, NAVY)], margin=0)
        tb(slide, x + w - 800000, y + i * row, 800000, row, [(fmt(v), size, True, NAVY, PP_ALIGN.RIGHT)], margin=0)

def hbar(slide, x, y, w, h, data, color=SLATE, colors=None, num_fmt='0.0"%"', size=9, gap=60, minv=None, maxv=None, series=None, series_colors=None, legend_on=False):
    cd = CategoryChartData(); cd.categories = list(data.keys()) if series is None else data
    if series is None:
        cd.add_series("v", list(data.values()))
    else:
        for name, vals in series: cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Emu(x), Emu(y), Emu(w), Emu(h), cd)
    ch = gf.chart; style_chart_text(ch, size)
    ch.has_legend = legend_on
    if legend_on:
        ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(size)
    ca = ch.category_axis; ca.reverse_order = True; ca.has_major_gridlines = False
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    ca.format.line.color.rgb = RGBColor(0xD0, 0xD3, 0xDA); ca.tick_labels.font.size = Pt(size)
    va = ch.value_axis; va.visible = False; va.has_major_gridlines = False
    if minv is not None: va.minimum_scale = minv
    if maxv is not None: va.maximum_scale = maxv
    plot = ch.plots[0]; plot.gap_width = gap
    if series is not None: plot.overlap = -10
    plot.has_data_labels = True
    dl = plot.data_labels; dl.number_format = num_fmt; dl.number_format_is_linked = False
    dl.font.size = Pt(size); dl.font.color.rgb = NAVY; dl.position = XL_LABEL_POSITION.OUTSIDE_END
    for si, s in enumerate(plot.series):
        s.invert_if_negative = False
        if series_colors:
            s.format.fill.solid(); s.format.fill.fore_color.rgb = series_colors[si]
        else:
            for i, pt in enumerate(s.points):
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = colors[i] if colors else color
    return ch


# ================================================================== YEAR-END REVIEW (generic body)
COLOR = {"NAVY": NAVY, "GOLD": GOLD, "SLATE": SLATE, "MINT": MINT, "ORANGE": ORANGE, "TIGER": TIGER,
         "MAUVE": MAUVE, "SKY": SKY, "PEACH": PEACH, "GREY": GREY}
H = A["holdings"]
AC_ORDER = ["Equities", "Commodities", "Private assets", "Fixed income", "Structured products",
            "Cash & money market", "Digital assets", "Hedge funds", "Multi-asset", "Derivatives"]
ac = {k: A["asset_class"].get(k, 0) for k in AC_ORDER}
REG_LABEL = {"Eurozone": "Europe ex-UK & CH", "Commodities (no region)": "Gold & commodities (no region)",
             "Global": "Global / multi-region", "EM": "Emerging markets",
             "Europe": "Europe (incl. UK & CH)"}
EUROPE = ("Eurozone", "Switzerland", "UK", "Europe")   # "Europe" = pan-European funds incl. UK & CH
region = {REG_LABEL.get(k, k): v for k, v in A["region"].items() if v >= 0.05}
eq_region = {REG_LABEL.get(k, k): v for k, v in A["eq_region"].items()}
eq_sector = A["eq_sector"]
METAL_CCY = ("XAU", "XAG", "XPT", "XPD")      # metal accounts are not currencies: always under "Other"
ccy = {k: v for k, v in A["ccy"].items() if v >= 2 and k not in METAL_CCY}
ccy["Other"] = sum(v for k, v in A["ccy"].items() if k not in ccy)
if ccy["Other"] < 0.05: ccy.pop("Other")
gold_phys = A["commodity_sub"].get("Gold (physical)", 0)
gold_miners = A["commodity_sub"].get("Gold miners", 0)
other_metals = A["commodity_sub"].get("Other metals & commodities", 0)
theme = A["theme"]
T = P.get("text", {})


def sgn(v, d=1):
    if v is None: return "n/a"
    if round(v, d) == 0: return f"{0:.{d}f}%"          # no "−0.0%" / "+0.0%"
    return f"{v:+.{d}f}%".replace("-", "−")


def pts(v):
    return f"{v:+.1f}".replace("-", "−")


def perf_ok(h):
    # written options: the statement TW perf of a short option is not meaningful for a client deck
    return h["perf_eur"] is not None and h["asset_class"] != "Derivatives" and not (h["is_account"] and h["ccy"] not in ("XAU", "XAG", "XPT"))


def bh_return(hs):
    """Buy-and-hold return of a group: current weights vs start weights w/(1+r)."""
    hs = [h for h in hs if perf_ok(h)]
    sw = sum(h.get("start_weight") or h["weight"] / (1 + h["perf_eur"] / 100) for h in hs)
    return (sum(h["weight"] for h in hs) / sw - 1) * 100 if sw else None


# ---- estimated YTD and contributions
start, contrib = {}, {}
for h in H:
    r = (h["perf_eur"] or 0) / 100 if perf_ok(h) else 0.0
    sw = h.get("start_weight") or h["weight"] / (1 + r); start[id(h)] = sw
    contrib[h["asset_class"]] = contrib.get(h["asset_class"], 0.0) + sw * r
SW = sum(start.values())
contrib = {k: v / SW * 100 for k, v in contrib.items()}
EST_YTD = sum(contrib.values())
EQ = lambda h: h["asset_class"] == "Equities"
eq_eu_ret = bh_return([h for h in H if EQ(h) and h["region"] in EUROPE])
eq_rest_ret = bh_return([h for h in H if EQ(h) and h["region"] not in EUROPE])
eq_eu_w = sum(h["weight"] for h in H if EQ(h) and h["region"] in EUROPE)
wm = [h["perf_eur"] for h in H if h["asset_class"] == "Commodities" and perf_ok(h)
      and any(k in h["desc"].upper() for k in ("XAG", "XPT", "SILVER", "PLATINUM"))
      and "DCI" not in h["desc"].upper()]       # spot exposure only: DCIs carry a coupon and a different start date

M = {  # placeholders available to profile / outlook texts
    "total_m": f"{A['total_eur']/1e6:.{int(P.get('total_decimals', 1))}f}", "total_eur": f"{BASE} {A['total_eur']/1e6:.{int(P.get('total_decimals', 1))}f}m", "base": BASE, "n": str(A["n"]),
    "est_ytd": sgn(EST_YTD), "eu_eq_ytd": sgn(eq_eu_ret), "rest_eq_ytd": sgn(eq_rest_ret),
    "gold_pct": pct(gold_phys + gold_miners), "gold_phys_pct": pct(gold_phys),
    "gold_ytd": f"{bh_return([h for h in H if h['sub'] == 'Gold (physical)']) or 0:.0f}%".replace("-", "−"),
    "white_metals_range": (f"{max(wm):.0f}% to {min(wm):.0f}%".replace("-", "−") if wm else "n/a"),
    "ai_pct": pct(theme.get("AI", 0)), "defence_pct": pct(theme.get("Defence", 0)), "energy_pct": pct(theme.get("Energy", 0)),
    "deriv_pct": pct(ac.get("Derivatives", 0)).replace("-", "−"),
    "eq_pct": pct(ac["Equities"]), "com_pct": pct(ac["Commodities"]), "pa_pct": pct(ac["Private assets"]),
    "fi_pct": pct(ac["Fixed income"]), "sp_pct": pct(ac["Structured products"]), "da_pct": pct(ac["Digital assets"]), "hf_pct": pct(ac["Hedge funds"]), "cash_pct": pct(ac["Cash & money market"]),
    "usd_pct": pct(A["ccy"].get("USD", 0)), "chf_pct": pct(A["ccy"].get("CHF", 0)), "eur_pct": pct(A["ccy"].get("EUR", 0)),
    "it_eq_pct": pct(eq_sector.get("Information technology", 0)),
    "eu_eq_share": pct(sum(A["eq_region"].get(k, 0) for k in EUROPE)), "us_eq_share": pct(A["eq_region"].get("US", 0)),
    "eu_eq_w": pct(eq_eu_w),
    "contrib_pa": pts(contrib.get("Private assets", 0)), "contrib_eq": pts(contrib.get("Equities", 0)),
    "contrib_com": pts(contrib.get("Commodities", 0)),
}
EV_ONE = {}
# "performance": "statement" -> use only the statement's own per-holding TW performance; no estimated
# portfolio / sleeve returns or contributions (the RM's choice when no official portfolio figure is given).
STATEMENT_ONLY = P.get("performance") == "statement"
if STATEMENT_ONLY:
    for k in ("est_ytd", "eu_eq_ytd", "rest_eq_ytd", "gold_ytd", "contrib_pa", "contrib_eq", "contrib_com"):
        M.pop(k, None)
# Official portfolio return given by the RM (profile "official_ytd", in %): placeholder {ytd}.
if P.get("official_ytd") is not None:
    M["ytd"] = sgn(float(P["official_ytd"]), int(P.get("official_ytd_decimals", 1)))
# Several accounts combined (no combined figure from the RM): "official_ytd_accounts": {"00": 0.32, "01": -3.51}
# gives one placeholder per account, {ytd_00}, {ytd_01}… – the deck never blends them into one number.
for k_, v_ in (P.get("official_ytd_accounts") or {}).items():
    M[f"ytd_{k_}"] = sgn(float(v_), int(P.get("official_ytd_decimals", 1)))


def F(text):
    """Fill {placeholders}; {ev:KEY} = event-window return of the holding whose description contains KEY."""
    text = re.sub(r"\{ev:([^}]+)\}", lambda m: EV_ONE.get(m.group(1), "n/a"), text)
    try:
        return text.format(**M)
    except KeyError as e:
        sys.exit(f"Unknown placeholder {e} in: {text}")


def kpi_row(slide, y, items, h=780000):
    k = len(items); kw = (W - (k - 1) * 120000) // k
    for i, (v, cap, col) in enumerate(items):
        kpi(slide, L + i * (kw + 120000), y, kw, h, F(v), F(cap), color=COLOR[col])


# ------------------------------------------------------------------ cover
cv = P["cover"]
cover = prs.slides[0]
for sh in cover.shapes:
    if sh.name == "Title 1":
        sh.text_frame.text = cv["title"]
    if sh.name == "Text Placeholder 5":
        tf = sh.text_frame
        lines = [F(cv["tagline"]), "", F(cv.get("prepared_for", "Prepared for our client")), "", F(cv["date_line"])]
        paras = tf.paragraphs
        for i, line in enumerate(lines):
            p = paras[i] if i < len(paras) else tf.add_paragraph()
            if p.runs:
                p.runs[0].text = line
                for r in p.runs[1:]: r.text = ""
            else:
                p.add_run().text = line
        for p in paras[len(lines):]:
            for r in p.runs: r.text = ""
template_n = len(prs.slides)

# ------------------------------------------------------------------ at a glance
s = new_slide(P.get("glance_title", "2026 at a glance"), F(T["glance_subtitle"]))
kpi_row(s, 2350000, T["glance_kpis"])
cw = (W - 2 * 150000) // 3; y = 3330000; h = 3550000
card(s, L, y, cw, h, "Your portfolio", [F(x) for x in T["your_portfolio"]], accent=SKY, body_size=12.5)
card(s, L + cw + 150000, y, cw, h, T.get("what_drove_title", "What drove 2026"), [F(x) for x in T["what_drove"]], accent=MINT, body_size=12.5)
card(s, L + 2 * (cw + 150000), y, cw, h, T.get("looking_ahead_title", "Looking to 2027"), [F(x) for x in O["looking_ahead"]], accent=ORANGE, body_size=12.5)

# ------------------------------------------------------------------ portfolio divider
dv = P.get("portfolio_divider", ["Your portfolio in 2026", "Allocation, exposures and results"])
divider(dv[0], dv[1])

# ------------------------------------------------------------------ asset class
s = new_slide("Allocation by asset class",
              F(T["asset_class_subtitle"]) if T.get("asset_class_subtitle") else
              F("Commodities include " + P["commodity_override_labels"] + ".") if P.get("commodity_override_labels") else None)
kw = (W - 4 * 120000) // 5; ky = 2380000
for i, (v, c) in enumerate([(M["total_eur"], "Total value"), (M["n"], "Positions"), (M["eq_pct"], "Equities"),
                            (M["gold_phys_pct"], "Physical gold") if gold_phys > 0 else
                            (pct(ac["Commodities"]), "Commodities") if ac["Commodities"] > 0 else
                            (M["sp_pct"], "Structured products"),
                            (M["pa_pct"], "Private assets") if ac["Private assets"] > 0 else
                            (M["fi_pct"], "Fixed income") if ac["Fixed income"] > 0 else
                            (M["sp_pct"], "Structured products") if ac["Structured products"] > 0 else (M["cash_pct"], "Cash")]):
    kpi(s, L + i * (kw + 120000), ky, kw, 720000, v, c)
header(s, L, 3300000, 5000000, "Allocation by asset class")
acd = {k: v for k, v in ac.items() if v >= 0.05}   # negligible lines (e.g. a near-zero warrant) are not drawn
cols = [AC_COLORS[k] for k in acd]
donut(s, L, 3620000, 2500000, 2500000, acd, cols)
legend(s, L + 2600000, 3700000, 2700000, acd, cols)
if ac["Commodities"] > 0:
    header(s, 6300000, 3300000, 3700000, "Inside the commodities sleeve")
    cs = {k: v for k, v in {"Physical gold": gold_phys, "Gold miners": gold_miners, "Other metals & commodities": other_metals}.items() if v > 0}
    ccol = [{"Physical gold": GOLD, "Gold miners": ORANGE, "Other metals & commodities": SLATE}[k] for k in cs]
    donut(s, 6300000, 3620000, 1650000, 1650000, cs, ccol)
    legend(s, 6300000, 5400000, 3700000, cs, ccol)
    if T.get("commodity_note"):
        tb(s, 6300000, 6250000, 3700000, 700000, [(F(T["commodity_note"]), 9, False, NAVY)], margin=0)

# ------------------------------------------------------------------ region & currency
s = new_slide("Allocation by region and currency", F(T["region_subtitle"]))
header(s, L, 2350000, 4600000, "Whole portfolio by region")
hbar(s, L, 2650000, 4600000, 3000000, region, colors=[MINT if "Gold" in k else SLATE for k in region])
header(s, 5418000, 2350000, 4600000, "Equity sleeve by region")
hbar(s, 5418000, 2600000, 4600000, 1950000, eq_region,
     colors=[SKY if k in ("Europe ex-UK & CH", "Switzerland", "UK", "Europe") else RGBColor(0xC5, 0xCB, 0xD8) for k in eq_region], size=8.5)
header(s, 5418000, 4600000, 4600000, "Currency exposure")
hbar(s, 5418000, 4880000, 4600000, 2150000, ccy, color=GOLD, size=8.5, gap=40)
tb(s, L, 5750000, 4600000, 1250000, [("What stands out", 11, True, NAVY)] + [(F(x), 9.5, False, NAVY) for x in T["region_notes"]],
   fill=LIGHT, margin=90000)

# ------------------------------------------------------------------ sectors & themes
s = new_slide("Sector allocation and themes", F(T["sector_subtitle"]))
header(s, L, 2350000, 4600000, "Equity sleeve by sector")
hbar(s, L, 2650000, 4600000, 3300000, eq_sector, colors=[TIGER if k == "Information technology" else SKY for k in eq_sector])
tb(s, L, 6000000, 4600000, 700000, [(T.get("sector_footnote",
    "'Diversified' = broad equity funds. Mining and gold-miner funds are shown under commodities when the client classifies them so."), 8.5, False, GREY)], margin=0)
header(s, 5418000, 2350000, 4600000, "Thematic exposure (% of total portfolio)")
tiles = P.get("theme_tiles", [])
if tiles:
    kw2 = (4600000 - (len(tiles) - 1) * 100000) // len(tiles)
    for i, (key, cap, col) in enumerate(tiles):
        kpi(s, 5418000 + i * (kw2 + 100000), 2700000, kw2, 800000, pct(theme.get(key, 0)), cap, color=COLOR[col])
card(s, 5418000, 3650000, 4600000, 3200000, "Reading the exposures", [F(x) for x in T["exposure_notes"]], accent=ORANGE, body_size=10)

# ------------------------------------------------------------------ results
if STATEMENT_ONLY:
    s = new_slide(T.get("results_title", "2026 performance by holding"), F(T["results_subtitle"]))
    SN = {h["desc"]: h.get("short_name") or h["desc"].title() for h in H}
    hp = [h for h in H if perf_ok(h) and (h["value_eur"] > 1000 or h.get("written_off")) and h["section"] != "Short-term instruments"]
    def prow(h): return [SN[h["desc"]], wlab0(h["weight"]), sgn(h["perf_eur"])]
    def wlab0(w): return "0.0%" if w == 0 else "<0.1%" if w < 0.05 else f"{w:.1f}%"
    def pc(ri, ci, v):
        if ci == 2 and v[:1] in "+−-": return MINT if v.startswith("+") else TIGER
    eqs = sorted([h for h in hp if EQ(h)], key=lambda h: -h["perf_eur"])
    rest = []; bold = set()
    for k in AC_ORDER:
        if k == "Equities": continue
        grp = sorted([h for h in hp if h["asset_class"] == k], key=lambda h: -h["perf_eur"])
        if not grp: continue
        rest.append([k, "\u00a0", "\u00a0"]); bold.add(len(rest))
        rest += [prow(h) for h in grp]
    al = [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT]
    grey = RGBColor(0xE4, 0xE7, 0xEE)
    PAGE_ROWS = 27                     # rows per column that still read at 8 pt
if STATEMENT_ONLY and len(eqs) + len(rest) > 2 * PAGE_ROWS:
    # Very long statements (e.g. 60+ single stocks): the table runs over as many slides as needed, two columns
    # per slide, each group with its own header row (repeated when a group continues in the next column).
    flat = [(["Equities", "\u00a0", "\u00a0"], True)] + [(prow(h), False) for h in eqs] + \
           [(r, i + 1 in bold) for i, r in enumerate(rest)]
    cols, cur_hdr = [], None
    col = []
    for r, is_h in flat:
        if is_h: cur_hdr = r
        if len(col) == PAGE_ROWS or (is_h and len(col) >= PAGE_ROWS - 2):   # no orphan group header at the bottom
            cols.append(col); col = [] if is_h else [(cur_hdr, True)]
        col.append((r, is_h))
    cols.append(col)
    rh = min(230000, 4700000 // (PAGE_ROWS + 1))
    for pi in range(0, len(cols), 2):
        if pi:
            s = new_slide(T.get("results_title", "2026 performance by holding") + " (continued)")
        for ci, c in enumerate(cols[pi:pi + 2]):
            hb = {i + 1 for i, (_, h_) in enumerate(c) if h_}
            table(s, L if ci == 0 else 5418000, 2350000, 4600000, [2.6, 0.8, 0.9],
                  [["Holding", "Weight", f"Perf. ({BASE})"]] + [r for r, _ in c],
                  size=8, row_h=rh, colors=pc, aligns=al, bold_rows=hb, fills={r: grey for r in hb})
elif STATEMENT_ONLY:
    left = [prow(h) for h in eqs]; lbold = set()
    if len(rest) > 26 and len(rest) > len(left) + 4:
        # Long statements: balance the two columns. The first rows of the other asset classes continue under the
        # equities (left), and a group split across the columns repeats its header on the right.
        m = max(0, (len(left) + len(rest) + 1) // 2 - len(left))
        while m > 0 and m in bold: m -= 1       # never leave a group header alone at the bottom of the left column
        for i, r in enumerate(rest[:m]):
            left.append(r)
            if i + 1 in bold: lbold.add(len(left))
        tail = rest[m:]; tbold = {i - m for i in bold if i > m}
        if tail and (m + 1) not in bold:
            hdr = next(rest[i - 1] for i in sorted(bold, reverse=True) if i <= m)
            tail = [hdr] + tail; tbold = {1} | {i + 1 for i in tbold}
        rest, bold = tail, tbold
    n = max(len(left), len(rest))
    fs = 8 if n <= 26 else 7.5
    rh = min(230000, 4700000 // (n + 1))
    table(s, L, 2350000, 4600000, [2.6, 0.8, 0.9], [["Equities", "Weight", f"Perf. ({BASE})"]] + left,
          size=fs, row_h=rh, colors=pc, aligns=al, bold_rows=lbold, fills={r: grey for r in lbold})
    table(s, 5418000, 2350000, 4608000, [2.6, 0.8, 0.9], [["Other asset classes", "Weight", f"Perf. ({BASE})"]] + rest,
          size=fs, row_h=rh, colors=pc, aligns=al, bold_rows=bold, fills={r: grey for r in bold})
else:
    s = new_slide("2026 results: what added and what cost", F(T["results_subtitle"]))
    header(s, L, 2350000, 5300000, "Contribution to YTD return by asset class (% points)")
    cdata = {k: contrib.get(k, 0) for k in sorted(contrib, key=lambda k: -contrib[k]) if abs(contrib.get(k, 0)) >= 0.005}
    lo = min(cdata.values()); hi = max(cdata.values())
    hbar(s, L, 2650000, 5300000, 3700000, cdata, colors=[MINT if v >= 0 else TIGER for v in cdata.values()],
         num_fmt='+0.0;-0.0', minv=min(-1, lo * 1.25), maxv=max(1, hi * 1.25))
    rows = [["Sleeve", "Weight", f"YTD ({BASE})"]]
    for k in AC_ORDER:
        if ac[k] <= 0: continue
        r = bh_return([h for h in H if h["asset_class"] == k])
        rows.append([k, pct(ac[k]), sgn(r)])
    def rcol(ri, ci, v):
        if ci == 2: return MINT if v.startswith("+") else TIGER
    table(s, 6200000, 2650000, 3826000, [2.0, 0.9, 1.0], rows, size=9.5, row_h=330000, colors=rcol,
          aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT])
    if T.get("results_box"):
        tb(s, 6200000, 5700000, 3826000, 1100000, [(F(T["results_box"][0]), 11, True, NAVY), (F(T["results_box"][1]), 10, False, NAVY)],
           fill=LIGHT, margin=90000)

# ------------------------------------------------------------------ best & worst
# performers_slide: false drops it (the contributors slide replaces it) – RM request, 3 Dec 2026.
SHORT = {h["desc"]: h.get("short_name") or "" for h in H}
def short(d):
    s_ = SHORT.get(d) or d.title()
    return s_
def wlab(w): return "0.0%" if w == 0 else "<0.1%" if w < 0.05 else f"{w:.1f}%"
if P.get("performers_slide", True):
    s = new_slide("Best and worst performers year to date", F(T["best_worst_subtitle"]))
    ps = [x for x in A["perf_sorted"] if x[3] is not None]
    top = {f"{short(d)}  ({wlab(w)})": p for d, a_, w, p, q, lo_ in ps[:10]}
    bot = {f"{short(d)}  ({wlab(w)})": p for d, a_, w, p, q, lo_ in ps[-10:][::-1]}
    header(s, L, 2350000, 4600000, f"Top 10 – performance in {BASE} (% of portfolio)")
    hbar(s, L, 2650000, 4600000, 4200000, top, color=MINT, num_fmt='+0.0"%";-0.0"%"', maxv=max(10, max(top.values()) * 1.25))
    if all(v <= 0 for v in bot.values()):
        # Losses drawn as bar lengths growing to the right (same geometry as the top-10 chart), the minus sign is in
        # the label and the title: a negative-only axis (max = 0) did not render in some PowerPoint viewers.
        header(s, 5418000, 2350000, 4600000, f"Bottom 10 – losses in {BASE} (% of portfolio)")
        hbar(s, 5418000, 2650000, 4600000, 4200000, {k: -v for k, v in bot.items()}, color=TIGER, num_fmt='"−"0.0"%"',
             maxv=max(10, max(-v for v in bot.values()) * 1.25))
    else:
        header(s, 5418000, 2350000, 4600000, f"Bottom 10 – performance in {BASE} (% of portfolio)")
        hbar(s, 5418000, 2650000, 4600000, 4200000, bot, color=TIGER, num_fmt='+0.0"%";-0.0"%"',
             minv=min(-10, min(bot.values()) * 1.3), maxv=max(0, max(bot.values()) * 1.3))

# ------------------------------------------------------------------ contributors & detractors
# Contribution of each holding to the YTD return, in percentage points: start-of-period weight x performance
# (start weight = weight / (1 + TW return), normalised over the portfolio) – RM request, 3 Dec 2026.
if P.get("contributors_slide", True):
    hc = {h["desc"]: start[id(h)] * (h["perf_eur"] / 100) / SW * 100 for h in H if perf_ok(h) and (h["value_eur"] > 1000 or h.get("written_off"))}
    pos = sorted([(d, v) for d, v in hc.items() if v > 0], key=lambda x: -x[1])[:10]
    neg = sorted([(d, v) for d, v in hc.items() if v < 0], key=lambda x: x[1])[:10]
    WT = {h["desc"]: h["weight"] for h in H}
    s = new_slide(T.get("contributors_title", "Main contributors and detractors"),
                  F(T.get("contributors_subtitle", "Contribution of each holding to the year's return: its weight in the portfolio multiplied by its performance, in percentage points. In brackets, % of the portfolio.")))
    # "asset_class_contrib": true adds a strip under the charts with the contribution of each asset class, the part
    # the statement cannot explain (official YTD - sum: fees, flows, positions sold) and the official YTD – RM request, 17 Dec 2026.
    ACC = P.get("asset_class_contrib", True) and P.get("official_ytd") is not None   # on by default (RM standing rule, 17 Dec 2026)
    ch_h = 3000000 if ACC else 4200000
    if pos:
        header(s, L, 2350000, 4600000, "Top 10 contributors (% points)")
        cp = {f"{short(d)}  ({wlab(WT[d])})": v for d, v in pos}
        hbar(s, L, 2650000, 4600000, ch_h, cp, color=MINT, num_fmt='+0.00', maxv=max(cp.values()) * 1.3)
    if neg:
        header(s, 5418000, 2350000, 4600000, "Top 10 detractors (% points)")
        cn = {f"{short(d)}  ({wlab(WT[d])})": -v for d, v in neg}
        hbar(s, 5418000, 2650000, 4600000, ch_h, cn, color=TIGER, num_fmt='"−"0.00', maxv=max(cn.values()) * 1.3)
    if ACC:
        header(s, L, 5750000, W, "Contribution by asset class (% points)")
        def p2(v): return "0.00" if round(v, 2) == 0 else f"{v:+.2f}".replace("-", "−")
        items = [(p2(v), k, MINT if v >= 0 else TIGER) for k, v in sorted(contrib.items(), key=lambda kv: -kv[1]) if abs(v) >= 0.005]
        off = float(P["official_ytd"])
        items += [(p2(off - sum(contrib.values())), "Fees, flows and sales", GREY),
                  (sgn(off, int(P.get("official_ytd_decimals", 1))), "Official YTD return", NAVY)]
        k = len(items); gap = 80000; kw = (W - (k - 1) * gap) // k
        for i, (v, cap, col) in enumerate(items):
            tb(s, L + i * (kw + gap), 6060000, kw, 640000, [(v, 14, True, col, PP_ALIGN.CENTER), (cap, 8, False, NAVY, PP_ALIGN.CENTER)],
               fill=LIGHT if i < k - 1 else WHITE, line=GOLD if i == k - 1 else None, anchor=MSO_ANCHOR.MIDDLE, margin=30000)
    print(f"contributions: sum {sum(hc.values()):+.2f} pts over {len(hc)} holdings")

# ------------------------------------------------------------------ optional market-event module
EV = P.get("market_event") or {}
if EV.get("enabled"):
    EA = json.load(open(EV["statement_analysis"], encoding="utf-8"))
    EH = EA["holdings"]
    for h in EH:
        if perf_ok(h):
            for key in re.findall(r"\{ev:([^}]+)\}", json.dumps(EV)):
                if key in h["desc"] and key not in EV_ONE:
                    EV_ONE[key] = sgn(h["perf_eur"])
    SEG = {
        "us_eq": lambda h: EQ(h) and h["region"] == "US",
        "eu_eq": lambda h: EQ(h) and h["region"] in ("Eurozone", "UK"),
        "ch_eq": lambda h: EQ(h) and h["region"] == "Switzerland",
        "eu_ch_eq": lambda h: EQ(h) and h["region"] in EUROPE,
        "all_eq": EQ,
        # equity exposure to technology: equity-section IT holdings + equity-linked notes on tech names
        "tech_eq": lambda h: (EQ(h) and h["sector"] == "Information technology")
                             or (h["asset_class"] == "Structured products" and h["sector"] == "Information technology"
                                 and not any(k in h["desc"].upper() for k in ("CLN", "CREDIT"))),
        "gold": lambda h: h["sub"] == "Gold (physical)",
        "silver": lambda h: any(k in h["desc"].upper() for k in ("XAG", "SILVER")),
        "pe": lambda h: h["asset_class"] == "Private assets",
        "ex_commodities": lambda h: h["asset_class"] != "Commodities",
        "total": lambda h: True,
    }
    evr = {k: bh_return([h for h in EH if f(h)]) for k, f in SEG.items()}
    for k, v in evr.items():
        M[f"ev_{k}"] = sgn(v); M[f"ev_{k}_abs"] = "n/a" if v is None else f"{abs(v):.1f}%"
    M["ev_total2"] = sgn(evr["total"], 2)
    divider(*EV["divider"])
    BLUE = RGBColor(0x1E, 0x6F, 0xB5); GREYBAR = RGBColor(0xC5, 0xCB, 0xD8)
    s = new_slide(EV["chart_title"], F(EV["chart_subtitle"]))
    header(s, L, 2350000, 6100000, f"{EV['window_label']}: market vs your holdings")
    cats = [p_[0] for p_ in EV["pairs"]]
    hbar(s, L, 2600000, 6100000, 4250000, cats,
         series=[("Market", [p_[1] for p_ in EV["pairs"]]), ("Your portfolio", [evr[p_[2]] for p_ in EV["pairs"]])],
         series_colors=[GREYBAR, BLUE], legend_on=True, num_fmt='+0.0"%";-0.0"%"', size=9, gap=55,
         minv=min(-12, min(v for p_ in EV["pairs"] for v in (p_[1], evr[p_[2]]) if v is not None) * 1.25), maxv=8)
    tb(s, L, 6870000, 6100000, 300000, [(EV["chart_note"], 8.5, False, GREY)], margin=0)
    RX = 7000000; RW = R - RX
    header(s, RX, 2350000, RW, EV["reasons_title"])
    yy = 2700000
    for i, (t_, b_, c_) in enumerate(EV["reasons"], 1):
        tb(s, RX, yy, 380000, 380000, [(str(i), 14, True, WHITE, PP_ALIGN.CENTER)], fill=COLOR[c_], anchor=MSO_ANCHOR.MIDDLE, margin=0, shape=MSO_SHAPE.OVAL)
        tb(s, RX + 480000, yy - 40000, RW - 480000, 1150000, [(t_, 12, True, NAVY), (b_, 10.5, False, NAVY)], margin=0)
        yy += 1350000
    s = new_slide(EV["resilience_title"], F(EV["resilience_subtitle"]))
    kpi_row(s, 2350000, EV["resilience_kpis"], h=900000)
    cw3 = (W - 2 * 150000) // 3; cy = 3450000; ch = 2250000
    for i, (t_, b_, c_) in enumerate(EV["resilience_cards"]):
        card(s, L + i * (cw3 + 150000), cy, cw3, ch, F(t_), ["§" + F(b_)], accent=COLOR[c_], body_size=12)
    tb(s, L, 5850000, W, 1000000, [(F(EV["weighed"][0]), 12, True, NAVY), (F(EV["weighed"][1]), 12, False, NAVY)], fill=LIGHT, margin=90000)

# ------------------------------------------------------------------ outlook
divider(O["divider"]["title"], O["divider"]["subtitle"])
mc = O["macro"]
s = new_slide(mc["title"], mc["subtitle"])
cw3 = (W - 2 * 150000) // 3
for i, (c_, col) in enumerate(zip(mc["cards"], (SKY, ORANGE, MINT))):
    card(s, L + i * (cw3 + 150000), 2350000, cw3, 2550000, c_["title"], c_["lines"], accent=col, body_size=12)
header(s, L, 5030000, W, mc["scenarios_header"])
rows = [[x[0] for x in mc["scenarios"]], [x[1] for x in mc["scenarios"]]]
table(s, L, 5330000, W, [1] * len(mc["scenarios"]), rows, size=9.5, row_h=650000, header_fill=GOLD)

cv_ = O["convictions"]
s = new_slide(cv_["title"], cv_["subtitle"])
notes = P.get("conviction_notes", {})
rows = [["Conviction", "In short", "For your portfolio"]]
for i, (cn, short_, note) in enumerate(cv_["rows"], 1):
    rows.append([cn, short_, F(notes.get(str(i), note))])
hl = set(P.get("conviction_highlight", []))
def cc10(ri, ci, v):
    if ci != 2: return None
    return MINT if ri in hl else SLATE
table(s, L, 2350000, W, [2.3, 2.7, 2.6], rows, size=9.5, row_h=415000, colors=cc10)

po = O["positioning"]
s = new_slide(po["title"], po["subtitle"])
rows = [["Asset class", "2027 direction"]] + po["asset_classes"]
def dcol(ri, ci, v):
    if ci != 1: return None
    if v.startswith(("Moderate overweight", "Overweight", "Neutral / over")): return MINT
    if v.startswith(("Underweight", "Unwind")): return TIGER
    return SLATE
table(s, L, 2350000, 4700000, [2.2, 2.3], rows, size=9.5, row_h=345000, colors=dcol)
rows = [["Region", "Stance", "2027 EPS / P/E"]] + po["regions"]
def rgc(ri, ci, v):
    if ci != 1: return None
    return MINT if v.startswith("Over") else (TIGER if v.startswith("Under") else SLATE)
table(s, 5550000, 2350000, 4476000, [1.5, 1.4, 1.4], rows, size=9.5, row_h=330000, colors=rgc)
card(s, 5550000, 5100000, 4476000, 1800000, po["styles_card"]["title"], po["styles_card"]["lines"], accent=MAUVE, body_size=11)

# ------------------------------------------------------------------ Important Information (disclaimer)
# Template layout "Disclaimer (general)" carries the English text; the slide is the penultimate one
# (just before the closing page) in every deck – RM request, 3 Dec 2026 (corrected from antepenultimate). "disclaimer_slide": false turns it off.
disc = None
if P.get("disclaimer_slide", True):
    disc = prs.slides.add_slide(next(l for l in prs.slide_layouts if l.name == "Disclaimer (general)"))
    for ph in list(disc.placeholders):
        ph._element.getparent().remove(ph._element)
    disc = prs.slides._sldIdLst[-1]

# ------------------------------------------------------------------ keep cover + new slides + final page
sldIdLst = prs.slides._sldIdLst
ids = list(sldIdLst)
final_page = ids[template_n - 1]
keep = [ids[0]] + [i for i in ids[template_n:] if i is not disc] + [final_page]
if disc is not None:
    keep.insert(len(keep) - 1, disc)
for el in ids:
    if el not in keep:
        prs.part.drop_rel(el.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'))
        sldIdLst.remove(el)
for el in keep[1:]:
    sldIdLst.remove(el); sldIdLst.append(el)
prs.save(OUT)
if __import__("os").environ.get("YER_DUMP"): json.dump({"M": M, "contrib": contrib, "sleeves": {k: bh_return([h for h in H if h["asset_class"] == k]) for k in AC_ORDER if ac[k] > 0}}, open(__import__("os").environ["YER_DUMP"], "w"), indent=1)
print(f"saved {OUT}: {len(prs.slides)} slides" + ("" if STATEMENT_ONLY else f" | est. YTD {EST_YTD:+.2f}% | Europe+CH+UK equities {eq_eu_ret:+.1f}% vs rest {eq_rest_ret:+.1f}%")
      + (f" | event total {M['ev_total2']}" if EV.get("enabled") else ""))
