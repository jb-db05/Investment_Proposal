// Advisory Portfolio Proposal — USD 400,000, Moderate profile
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "proposal.pptx";
const HERE = __dirname;

// ---------- Brand ----------
const NAVY = "202945", SLATE = "4B5F80", ORANGE = "FF6C0E", AMBER = "FFA400", GOLD = "FFC545";
const MINT = "3BAF90", MAUVE = "AC5D85", LIGHT = "F3F4F7", TINT = "FFF1E6", GREY = "6B7385", WHITE = "FFFFFF";
const FONT = "Inter";
const THEME = {
  name: "Syz Proposal", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: NAVY, lt1: WHITE, dk2: SLATE, lt2: LIGHT, accent1: ORANGE, accent2: AMBER, accent3: NAVY,
    accent4: MINT, accent5: MAUVE, accent6: GOLD, hlink: ORANGE, folHlink: SLATE },
};

// ---------- Portfolio data (from the user's proposal) ----------
const TOTAL = 400000;
const HOLDINGS = [
  ["Cash & Money Market", "Syz AM Money Market USD", "CH0345888363", 3],
  ["Government Bonds", "iShares US Government Bond 3–7Y ETF", "IE00B3VWN393", 25],
  ["Investment Grade Bonds", "iMGP US Core Plus Fund", "LU0970691159", 20],
  ["Emerging Market Bonds", "Neuberger Short Duration EM", "IE00BTKH9Z19", 10],
  ["High Yield Bonds", "BNY Mellon Short Duration High Yield", "IE00BD5CV864", 6],
  ["US Equities", "iShares Core S&P 500 ETF", "IE00B5BMR087", 13],
  ["US Equities", "Xtrackers S&P 500 Equal Weight", "IE00BLNMYC90", 7],
  ["Global Equities", "Syz Core Equities Certificate", "CH0410022534", 5],
  ["Alternative Investments", "Syz Capital Uncorrelated USD", "LU0303831415", 9],
  ["Commodities", "WisdomTree Metals ETF", "JE00B588CD74", 2],
];
const CLASSES = [
  ["Fixed Income", 61, NAVY],
  ["Equities", 25, ORANGE],
  ["Alternative Investments", 9, MINT],
  ["Cash & Money Market", 3, GOLD],
  ["Commodities", 2, MAUVE],
];
if (HOLDINGS.reduce((s, h) => s + h[3], 0) !== 100) throw new Error("holdings do not sum to 100");
if (CLASSES.reduce((s, c) => s + c[1], 0) !== 100) throw new Error("classes do not sum to 100");
const usd = (pct) => "USD " + Math.round((TOTAL * pct) / 100).toLocaleString("en-US");
const amt = (pct) => Math.round((TOTAL * pct) / 100).toLocaleString("en-US");

// ---------- Helpers ----------
async function icon(Comp, color = WHITE, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
const LOGO = path.join(HERE, "syz_logo.png");
const GRAD = path.join(HERE, "gradient.png");
const W = 13.333, H = 7.5, MX = 0.6, CW = W - 2 * MX;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Advisory Portfolio Proposal – USD 400,000 – Moderate";
pres.author = "Banque Syz";
pres.company = "Banque Syz";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: WHITE },
  objects: [
    { image: { path: LOGO, x: 12.15, y: 0.35, w: 0.62, h: 0.56 } },
    { text: { text: "Banque Syz  |  Advisory Portfolio Proposal  |  December 2026  |  Private & confidential",
      options: { x: MX, y: 7.0, w: 9, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, margin: 0 } } },
  ],
  slideNumber: { x: 12.33, y: 7.0, w: 0.4, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, align: "right" },
  placeholders: [],
});
pres.defineSlideMaster({ title: "DARK", background: { color: NAVY }, objects: [] });

function base(title, kicker, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { x: MX, y: 0.4, w: 11.2, h: 0.7, fontSize: 28, bold: true, color: ORANGE, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
  if (kicker) s.addText(kicker, { x: MX, y: 1.1, w: 11.2, h: 0.4, fontSize: 14, color: SLATE, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
  return s;
}
function source(s, text, y = 6.62) {
  s.addText(text, { x: MX, y, w: CW, h: 0.28, fontSize: 9, italic: true, color: GREY, fontFace: FONT, margin: 0, isTextBox: true });
}
const shadow = () => ({ type: "outer", color: "1F2937", opacity: 0.12, blur: 8, offset: 2, angle: 90 });
function card(s, x, y, w, h, fill = LIGHT, name) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { color: fill }, shadow: shadow(), objectName: name });
}
async function iconCircle(s, Comp, x, y, d, bg = ORANGE, fg = WHITE) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg } });
  const pad = d * 0.26;
  s.addImage({ data: await icon(Comp, fg), x: x + pad, y: y + pad, w: d - 2 * pad, h: d - 2 * pad });
}
const T = (text, o = {}) => ({ text, options: o });

(async () => {
  // =========================== 1. COVER ===========================
  pres.addSection({ title: "Introduction" });
  {
    const s = pres.addSlide({ masterName: "DARK", sectionTitle: "Introduction" });
    s.addImage({ path: GRAD, x: 8.2, y: 0, w: 5.133, h: 7.5, sizing: { type: "cover", w: 5.133, h: 7.5 } });
    s.addImage({ path: LOGO, x: MX, y: 0.6, w: 1.0, h: 0.9 });
    s.addText("BANQUE SYZ  |  PRIVATE BANKING", { x: MX, y: 2.05, w: 7, h: 0.35, fontSize: 12, bold: true, color: ORANGE, charSpacing: 3, fontFace: FONT, margin: 0, isTextBox: true });
    s.addText("Advisory Portfolio Proposal", { x: MX, y: 2.45, w: 7.4, h: 1.5, fontSize: 40, bold: true, color: WHITE, fontFace: FONT, margin: 0, isTextBox: true });
    s.addText("A moderate, income-led US dollar portfolio for 2027", { x: MX, y: 4.1, w: 7.4, h: 0.5, fontSize: 18, color: "C9CEDB", fontFace: FONT, margin: 0, isTextBox: true });
    s.addText("Prepared for a prospective client  ·  December 2026", { x: MX, y: 6.5, w: 7, h: 0.35, fontSize: 12, color: "9AA3B8", fontFace: FONT, margin: 0, isTextBox: true });

    const rx = 8.75, rw = 4.1;
    const stats = [["USD 400,000", "Investment amount"], ["Moderate", "Investment profile"], ["10 positions", "Funds, ETFs and one certificate"], ["≤ 5 years", "Target bond duration"]];
    stats.forEach(([v, l], i) => {
      const y = 1.25 + i * 1.3;
      s.addText(v, { x: rx, y, w: rw, h: 0.6, fontSize: 28, bold: true, color: WHITE, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(l, { x: rx, y: y + 0.58, w: rw, h: 0.35, fontSize: 13, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
    });
    s.addNotes("Cover. Proposal for a prospective client: USD 400,000, Moderate profile, 10 positions, fixed income duration target max 5 years.");
  }

  // =========================== 2. AT A GLANCE ===========================
  {
    const s = base("The proposal at a glance", "A balanced USD portfolio: income first, measured growth, real diversification", "Introduction");
    const tiles = [["USD 400,000", "Investment amount"], ["Moderate", "Investment profile"], ["10", "Positions, all in USD"], ["≤ 5 yrs", "Target fixed income duration"]];
    tiles.forEach(([v, l], i) => {
      const x = MX + (i % 2) * 2.95, y = 1.8 + Math.floor(i / 2) * 2.0;
      card(s, x, y, 2.75, 1.75, LIGHT, "tile" + i);
      s.addText(v, { x: x + 0.25, y: y + 0.3, w: 2.3, h: 0.7, fontSize: 24, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(l, { x: x + 0.25, y: y + 1.0, w: 2.3, h: 0.5, fontSize: 13, color: SLATE, fontFace: FONT, margin: 0, isTextBox: true });
    });

    const rx = 6.9, rw = W - MX - rx;
    s.addText("What the portfolio is built to do", { x: rx, y: 1.8, w: rw, h: 0.4, fontSize: 17, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
    const rows = [
      [fa.FaHandHoldingUsd, "Generate steady income", "61% in fixed income, anchored in US Treasuries and short-dated credit, with duration kept at 5 years or less."],
      [fa.FaChartLine, "Participate in equity growth", "25% in equities: S&P 500 core, an equal-weight sleeve to reduce mega-cap concentration, and Syz global equities."],
      [fa.FaShieldAlt, "Cushion market drawdowns", "9% in uncorrelated alternatives, 2% in metals and 3% in money market for liquidity."],
    ];
    for (let i = 0; i < rows.length; i++) {
      const y = 2.4 + i * 1.18;
      await iconCircle(s, rows[i][0], rx, y, 0.62);
      s.addText(rows[i][1], { x: rx + 0.85, y: y - 0.02, w: rw - 0.85, h: 0.35, fontSize: 15, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(rows[i][2], { x: rx + 0.85, y: y + 0.33, w: rw - 0.85, h: 0.72, fontSize: 12, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    }

    // allocation strip
    let x = MX; const by = 5.95, bh = 0.32;
    CLASSES.forEach(([n, p, c]) => {
      const w = (CW * p) / 100;
      s.addShape(pres.shapes.RECTANGLE, { x, y: by, w, h: bh, fill: { color: c }, line: { color: WHITE, width: 1 } });
      x += w;
    });
    s.addText(CLASSES.map(([n, p, c], i) => [T("■ ", { color: c, fontSize: 12 }), T(`${n} ${p}%`, { color: NAVY, fontSize: 11.5, bold: i === 0 }), T(i < CLASSES.length - 1 ? "      " : "", {})]).flat(),
      { x: MX, y: by + 0.4, w: CW, h: 0.3, fontFace: FONT, margin: 0, isTextBox: true });
  }

  // =========================== 3. FIVE PILLARS ===========================
  pres.addSection({ title: "Our market view" });
  {
    const s = base("Our market view: the five allocation pillars", "Banque Syz Investment Committee, November 2026", "Our market view");
    const P = [
      [fa.FaGlobeAmericas, "Macro cycle", "Neutral", AMBER, "Business cycle intact but cooling. Energy prices and higher rates are slowing parts of the economy."],
      [fa.FaTint, "Liquidity", "Moderately negative", ORANGE, "Monetary policy, lending standards and financial conditions are now neutral to mildly restrictive."],
      [fa.FaChartBar, "Earnings growth", "Positive", MINT, "2026 earnings growth expectations rose to +34.8% in the US and +24.1% in Europe; 2027 estimates revised up."],
      [fa.FaBalanceScale, "Valuations", "Positive", MINT, "US forward P/E has compressed sharply in a year; Europe, Japan and EM trade at or below historical averages."],
      [fa.FaCompass, "Market factors", "Neutral", AMBER, "Trend, technical and sentiment signals have weakened in the US and Europe: pillar downgraded to neutral."],
    ];
    const cw = 2.25, gap = (CW - 5 * cw) / 4, y = 1.8, h = 3.85;
    for (let i = 0; i < P.length; i++) {
      const [ic, name, status, col, txt] = P[i];
      const x = MX + i * (cw + gap);
      card(s, x, y, cw, h, LIGHT, "pillar" + i);
      await iconCircle(s, ic, x + 0.22, y + 0.25, 0.6, NAVY);
      s.addText(name, { x: x + 0.22, y: y + 1.0, w: cw - 0.4, h: 0.4, fontSize: 15, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.22, y: y + 1.45, w: cw - 0.44, h: 0.36, rectRadius: 0.08, fill: { color: col }, line: { color: col } });
      s.addText(status, { x: x + 0.22, y: y + 1.45, w: cw - 0.44, h: 0.36, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(txt, { x: x + 0.22, y: y + 1.95, w: cw - 0.4, h: 1.8, fontSize: 12.5, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    }
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: MX, y: 5.85, w: CW, h: 0.62, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([T("House view:  ", { bold: true, color: GOLD }), T("neutral equities  ·  moderate underweight fixed income (favour 1–10y)  ·  overweight cash and gold  ·  neutral hedge funds", { color: WHITE })],
      { x: MX + 0.3, y: 5.85, w: CW - 0.6, h: 0.62, fontSize: 12.5, valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });
    source(s, "Source: Banque Syz, Investment Conclusions – Long Version, November 2026.");
  }

  // =========================== 4. SCENARIOS + EARNINGS ===========================
  {
    const s = base("2027: moderation is our base case", "Growth and inflation should cool, but volatility is back", "Our market view");
    s.addText("Syz Macro Clock: scenario probabilities for 2027", { x: MX, y: 1.75, w: 6.6, h: 0.35, fontSize: 14, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
    s.addChart(pres.charts.BAR, [{ name: "Probability", labels: ["Moderation (base case)", "Overheating to recession", "Slowdown", "Stagflationary trap"], values: [45, 25, 20, 10] }], {
      x: MX, y: 2.1, w: 6.6, h: 3.1, barDir: "bar", catAxisOrientation: "maxMin",
      chartColors: [ORANGE, SLATE, SLATE, SLATE], barGapWidthPct: 45,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 12, catAxisLabelFontFace: FONT, catAxisLineShow: false,
      valAxisHidden: true, valAxisMaxVal: 55, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    });
    s.addText([
      T("Moderation (45%): ", { bold: true, color: NAVY }), T("growth still good but slowing, headline inflation easing. ", { color: SLATE }),
      T("Main alternative (25%): ", { bold: true, color: NAVY }), T("sticky inflation forces central banks to tighten hard.", { color: SLATE }),
    ], { x: MX, y: 5.3, w: 6.6, h: 0.8, fontSize: 11.5, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });

    const rx = 7.65, rw = W - MX - rx;
    s.addText("Q3 earnings: strong season, sharp sell-off", { x: rx, y: 1.75, w: rw, h: 0.35, fontSize: 14, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
    const st = [["+31.9%", "S&P 500 Q3 earnings growth, year on year"], ["84%", "of companies beat earnings estimates"], ["18.3x", "forward P/E, vs 19.8x 5-year average"], ["5.13%", "US 10-year Treasury yield (16 Nov)"]];
    const tw = (rw - 0.25) / 2;
    st.forEach(([v, l], i) => {
      const x = rx + (i % 2) * (tw + 0.25), y = 2.2 + Math.floor(i / 2) * 1.42;
      card(s, x, y, tw, 1.25, TINT, "stat" + i);
      s.addText(v, { x: x + 0.2, y: y + 0.12, w: tw - 0.4, h: 0.55, fontSize: 26, bold: true, color: ORANGE, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(l, { x: x + 0.2, y: y + 0.66, w: tw - 0.4, h: 0.5, fontSize: 11, color: NAVY, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: 5.1, w: rw, h: 1.1, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([T("For this portfolio: ", { bold: true, color: GOLD }), T("earnings support equities, but higher yields and the cost of financing AI investment raise volatility. We keep equities measured and lock in yields at short-to-intermediate maturities.", { color: WHITE })],
      { x: rx + 0.25, y: 5.1, w: rw - 0.5, h: 1.1, fontSize: 11.5, valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });
    source(s, "Sources: Banque Syz Investment Conclusions, Nov 2026 (scenarios); Syz Earnings Pulse, 23 Nov 2026, citing FactSet and Bloomberg (earnings data as of 13 Nov, 91% reported).");
  }

  // =========================== 5. HOUSE VIEW -> PORTFOLIO ===========================
  pres.addSection({ title: "The portfolio" });
  {
    const s = base("From our house view to your portfolio", "How each Investment Committee conviction is expressed in the proposal", "The portfolio");
    const hdr = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 12 } });
    const rows = [
      ["Government bonds", "Neutral on 1–10 year government bonds; underweight 10 years and longer", "25% in 3–7 year US Treasuries; no long-dated government bonds"],
      ["Corporate credit", "Neutral, with a clear preference for shorter maturities, especially in high yield", "20% US core-plus bonds; 6% short-duration high yield"],
      ["Emerging market debt", "Neutral; favour short and medium maturities of selected issuers", "10% short-duration EM debt"],
      ["Equities", "Neutral; blend cap-weighted and equal-weighted indices to avoid concentration", "13% S&P 500, 7% S&P 500 equal weight, 5% Syz global equities"],
      ["Hedge funds", "Neutral; keep hedge funds as diversifiers", "9% Syz Capital Uncorrelated"],
      ["Commodities", "Commodities neutral; gold overweight as a debasement hedge", "2% metals ETF"],
      ["US dollar", "Positive near term on rate differentials and safe-haven demand", "USD reference currency; all positions in USD"],
    ];
    const data = [[hdr("Asset class"), hdr("Syz house view, November 2026"), hdr("How the portfolio expresses it")]];
    rows.forEach((r, i) => {
      const fill = { color: i % 2 ? WHITE : LIGHT };
      data.push([{ text: r[0], options: { bold: true, color: NAVY, fill } }, { text: r[1], options: { color: SLATE, fill } }, { text: r[2], options: { color: NAVY, fill } }]);
    });
    s.addTable(data, { x: MX, y: 1.75, w: CW, colW: [2.4, 5.0, 4.733], fontSize: 11.5, fontFace: FONT, rowH: 0.56, valign: "middle", margin: [0.04, 0.12, 0.04, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    source(s, "Sources: Banque Syz Investment Conclusions, Nov 2026 (tactical preference matrix and investment views); Syz Global Outlook 2027 (equity blending, diversifiers).");
  }

  // =========================== 6. ASSET ALLOCATION ===========================
  {
    const s = base("Strategic asset allocation", "Five building blocks, weighted for a moderate risk profile", "The portfolio");
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Allocation", labels: CLASSES.map((c) => c[0]), values: CLASSES.map((c) => c[1]) }], {
      x: MX, y: 1.7, w: 5.2, h: 4.9, holeSize: 62, chartColors: CLASSES.map((c) => c[2]), showLegend: false, showValue: false, showPercent: false,
      dataBorder: { pt: 2, color: WHITE },
    });
    s.addText([T("USD", { fontSize: 14, color: SLATE, breakLine: true }), T("400,000", { fontSize: 28, bold: true, color: NAVY })],
      { x: MX + 1.35, y: 3.65, w: 2.5, h: 1.0, align: "center", valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });

    const rx = 6.4, rw = W - MX - rx;
    const desc = {
      "Fixed Income": "Treasuries, core-plus, EM and high yield, all short to intermediate",
      "Equities": "US large caps, equal weight and Syz global equities",
      "Alternative Investments": "Hedge fund strategy with low correlation to markets",
      "Cash & Money Market": "Liquidity buffer and dry powder",
      "Commodities": "Metals as an inflation and debasement hedge",
    };
    CLASSES.forEach(([n, p, c], i) => {
      const y = 1.8 + i * 0.95;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: y + 0.12, w: 0.22, h: 0.22, rectRadius: 0.04, fill: { color: c }, line: { color: c } });
      s.addText(n, { x: rx + 0.4, y, w: 3.6, h: 0.42, fontSize: 15, bold: true, color: NAVY, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
      s.addText(desc[n], { x: rx + 0.4, y: y + 0.4, w: 3.9, h: 0.38, fontSize: 11, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
      s.addText(p + "%", { x: rx + 4.3, y, w: 1.1, h: 0.42, fontSize: 20, bold: true, color: c === GOLD ? "B88600" : c, align: "right", fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
      s.addText(usd(p), { x: rx + 4.3, y: y + 0.4, w: 1.1 + 0.03, h: 0.38, fontSize: 11, color: SLATE, align: "right", fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
      if (i < CLASSES.length - 1) s.addShape(pres.shapes.LINE, { x: rx, y: y + 0.86, w: rw, h: 0, line: { color: "E3E6ED", width: 0.75 } });
    });
  }

  // =========================== 7. HOLDINGS ===========================
  {
    const s = base("Proposed holdings", "Ten liquid positions, all denominated in US dollars", "The portfolio");
    const hdr = (t, align = "left") => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, align } });
    const data = [[hdr("Asset class"), hdr("Instrument"), hdr("ISIN"), hdr("Weight", "right"), hdr("Amount (USD)", "right")]];
    HOLDINGS.forEach((h, i) => {
      const fill = { color: i % 2 ? WHITE : LIGHT };
      data.push([
        { text: h[0], options: { color: SLATE, fill } },
        { text: h[1], options: { color: NAVY, bold: true, fill } },
        { text: h[2], options: { color: SLATE, fill } },
        { text: h[3] + "%", options: { color: NAVY, bold: true, align: "right", fill } },
        { text: amt(h[3]), options: { color: NAVY, align: "right", fill } },
      ]);
    });
    const tf = { color: ORANGE };
    data.push([
      { text: "Total", options: { bold: true, color: WHITE, fill: tf } }, { text: "10 positions", options: { bold: true, color: WHITE, fill: tf } },
      { text: "", options: { fill: tf } }, { text: "100%", options: { bold: true, color: WHITE, align: "right", fill: tf } },
      { text: amt(100), options: { bold: true, color: WHITE, align: "right", fill: tf } },
    ]);
    s.addTable(data, { x: MX, y: 1.72, w: CW, colW: [2.6, 4.4, 2.1, 1.3, 1.733], fontSize: 12, fontFace: FONT, rowH: 0.39, valign: "middle", margin: [0.03, 0.12, 0.03, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    source(s, "Amounts are indicative, based on an investment of USD 400,000 at the target weights, before costs and rounding to tradable units.");
  }

  // =========================== 8. FIXED INCOME ===========================
  {
    const s = base("Fixed income: 61%, with duration kept short", "Quality income from four complementary sources, with a target duration of 5 years or less", "The portfolio");
    card(s, MX, 1.75, 4.9, 1.55, TINT, "fi-stat");
    s.addText("61%", { x: MX + 0.3, y: 1.9, w: 2.1, h: 0.8, fontSize: 40, bold: true, color: ORANGE, fontFace: FONT, margin: 0, isTextBox: true });
    s.addText(usd(61), { x: MX + 0.3, y: 2.7, w: 2.2, h: 0.4, fontSize: 13, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
    s.addText([T("≤ 5 yrs", { bold: true, fontSize: 22, color: NAVY, breakLine: true }), T("target duration", { fontSize: 12, color: SLATE })],
      { x: MX + 2.6, y: 1.95, w: 2.1, h: 1.1, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
    s.addChart(pres.charts.BAR, [{ name: "Weight", labels: ["US Treasuries 3–7Y", "US Core Plus", "Short Duration EM", "Short Duration HY"], values: [25, 20, 10, 6] }], {
      x: MX, y: 3.5, w: 4.9, h: 2.9, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [NAVY], barGapWidthPct: 50,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 11, catAxisLabelFontFace: FONT, catAxisLineShow: false,
      valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 32, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: "Weight in total portfolio", titleFontSize: 12, titleColor: SLATE, titleFontFace: FONT,
    });
    const F = [
      ["iShares US Government Bond 3–7Y ETF", 25, "High-quality anchor: intermediate US Treasuries, in line with our neutral view on 1–10 year government bonds."],
      ["iMGP US Core Plus Fund", 20, "Actively managed US bond fund: an investment grade core with flexibility to add yield."],
      ["Neuberger Short Duration EM", 10, "Short-dated emerging market debt, matching our preference for short and medium maturities."],
      ["BNY Mellon Short Duration High Yield", 6, "High yield carry with short maturities, limiting sensitivity to rates and credit spreads."],
    ];
    const rx = 5.85, rw = W - MX - rx;
    F.forEach(([n, p, d], i) => {
      const y = 1.75 + i * 1.18;
      card(s, rx, y, rw, 1.02, LIGHT, "fi" + i);
      s.addText(n, { x: rx + 0.25, y: y + 0.1, w: rw - 1.5, h: 0.36, fontSize: 13.5, bold: true, color: NAVY, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx + rw - 1.1, y: y + 0.12, w: 0.85, h: 0.32, rectRadius: 0.08, fill: { color: NAVY }, line: { color: NAVY } });
      s.addText(p + "%", { x: rx + rw - 1.1, y: y + 0.12, w: 0.85, h: 0.32, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(d, { x: rx + 0.25, y: y + 0.48, w: rw - 0.5, h: 0.48, fontSize: 11.5, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    });
    s.addText("Why short duration: the US 10-year yield is above 5% and central banks are still hiking. Shorter maturities capture today's yields while limiting price swings if long-term rates rise further.",
      { x: rx, y: 6.5 - 0.02, w: rw, h: 0.42, fontSize: 10.5, italic: true, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
  }

  // =========================== 9. EQUITIES ===========================
  {
    const s = base("Equities: 25%, growth without concentration", "A cap-weighted core, an equal-weight complement and a global sleeve", "The portfolio");
    const E = [
      [fa.FaLandmark, "iShares Core S&P 500 ETF", 13, "Core exposure to US large caps, where earnings momentum remains strongest."],
      [fa.FaBalanceScale, "Xtrackers S&P 500 Equal Weight", 7, "Each S&P 500 company at the same weight, reducing dependence on a few mega-caps."],
      [fa.FaGlobeEurope, "Syz Core Equities Certificate", 5, "Global equity exposure through a Syz certificate, broadening the sleeve beyond the US."],
    ];
    const cw = (CW - 2 * 0.3) / 3;
    for (let i = 0; i < E.length; i++) {
      const [ic, n, p, d] = E[i];
      const x = MX + i * (cw + 0.3), y = 1.75;
      card(s, x, y, cw, 2.15, LIGHT, "eq" + i);
      await iconCircle(s, ic, x + 0.25, y + 0.25, 0.6, ORANGE);
      s.addText(p + "%", { x: x + cw - 1.55, y: y + 0.2, w: 1.3, h: 0.65, fontSize: 30, bold: true, color: ORANGE, align: "right", fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(n, { x: x + 0.25, y: y + 1.0, w: cw - 0.5, h: 0.36, fontSize: 14, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(d, { x: x + 0.25, y: y + 1.38, w: cw - 0.5, h: 0.7, fontSize: 11.5, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    }
    // Mag 7 vs 493 chart
    s.addChart(pres.charts.BAR, [
      { name: "Magnificent 7", labels: ["Q3 2026", "Q4 2026e"], values: [22.6, 22.6] },
      { name: "Other 493", labels: ["Q3 2026", "Q4 2026e"], values: [32.6, 30.8] },
    ], {
      x: MX, y: 4.15, w: 5.6, h: 2.4, barDir: "col", chartColors: [NAVY, ORANGE], barGapWidthPct: 60,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', dataLabelColor: NAVY, dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 11, catAxisLabelFontFace: FONT, valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 40,
      valGridLine: { style: "none" }, catGridLine: { style: "none" },
      showLegend: true, legendPos: "r", legendFontSize: 11, legendColor: NAVY, legendFontFace: FONT,
      showTitle: true, title: "S&P 500 earnings growth, year on year", titleFontSize: 12, titleColor: SLATE, titleFontFace: FONT,
    });
    const rx = 6.6, rw = W - MX - rx;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: 4.25, w: rw, h: 2.2, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([
      T("Why add equal weight?", { bold: true, color: GOLD, fontSize: 14, breakLine: true }),
      T("In Q3 2026 the other 493 S&P 500 companies grew earnings faster than the Magnificent 7, for the first time since Q4 2022. ", { color: WHITE }),
      T("Earnings growth is broadening beyond AI, while the largest stocks carry the most risk around heavy AI capital spending. An equal-weight sleeve captures that broadening.", { color: WHITE }),
    ], { x: rx + 0.3, y: 4.25, w: rw - 0.6, h: 2.2, fontSize: 12, valign: "middle", fontFace: FONT, margin: 0, paraSpaceAfter: 6, isTextBox: true });
    source(s, "Source: Syz Earnings Pulse, 23 Nov 2026, citing FactSet (Mag 7 vs other 493 as of 30 Oct 2026, before NVIDIA's results).");
  }

  // =========================== 10. DIVERSIFIERS ===========================
  {
    const s = base("Diversifiers and liquidity: 14%", "Positions designed to behave differently from stocks and bonds", "The portfolio");
    const D = [
      [fa.FaShieldAlt, MINT, "Alternative investments", 9, "Syz Capital Uncorrelated USD", "LU0303831415",
        "A hedge fund strategy that aims for returns with low correlation to equity and bond markets.",
        "Our house view keeps hedge funds as a core diversifier."],
      [fa.FaCoins, MAUVE, "Commodities", 2, "WisdomTree Metals ETF", "JE00B588CD74",
        "Metals exposure as a hedge against inflation and currency debasement.",
        "Gold remains overweight; broader commodities have moved to neutral."],
      [fa.FaPiggyBank, "D99A00", "Cash & Money Market", 3, "Syz AM Money Market USD", "CH0345888363",
        "Daily liquidity earning short-term USD rates.",
        "Dry powder to add to equities on market pullbacks."],
    ];
    const cw = (CW - 2 * 0.3) / 3;
    for (let i = 0; i < D.length; i++) {
      const [ic, col, cls, p, n, isin, role, view] = D[i];
      const x = MX + i * (cw + 0.3), y = 1.75, h = 4.55;
      card(s, x, y, cw, h, LIGHT, "div" + i);
      await iconCircle(s, ic, x + 0.3, y + 0.3, 0.75, col);
      s.addText(p + "%", { x: x + cw - 1.8, y: y + 0.25, w: 1.5, h: 0.85, fontSize: 40, bold: true, color: col, align: "right", fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(cls.toUpperCase(), { x: x + 0.3, y: y + 1.3, w: cw - 0.6, h: 0.3, fontSize: 11, bold: true, color: col, charSpacing: 1, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(n, { x: x + 0.3, y: y + 1.62, w: cw - 0.6, h: 0.4, fontSize: 15, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(isin + "  ·  " + usd(p), { x: x + 0.3, y: y + 2.02, w: cw - 0.6, h: 0.3, fontSize: 11, color: GREY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText([T("Role", { bold: true, color: NAVY, breakLine: true }), T(role, { color: SLATE })], { x: x + 0.3, y: y + 2.5, w: cw - 0.6, h: 1.0, fontSize: 12, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
      s.addText([T("Link to our view", { bold: true, color: NAVY, breakLine: true }), T(view, { color: SLATE })], { x: x + 0.3, y: y + 3.55, w: cw - 0.6, h: 1.0, fontSize: 12, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    }
  }

  // =========================== 11. RISKS ===========================
  pres.addSection({ title: "Risks and next steps" });
  {
    const s = base("The risks we watch, and how the portfolio responds", "Our three main risks to the 2027 outlook", "Risks and next steps");
    const R = [
      [fa.FaUniversity, "Hawkish central banks and the AI capex cycle", "Rate hikes and a US 10-year yield above 5% raise the cost of financing an estimated USD 595bn hyperscaler funding gap in 2027–28.",
        "Bond duration capped at 5 years; the equal-weight sleeve limits reliance on mega-cap AI names."],
      [fa.FaOilCan, "Geopolitical and energy shocks", "The Middle East conflict could keep energy prices higher for longer and push inflation back up (stagflationary trap: 10% probability).",
        "Metals, uncorrelated alternatives and short-dated credit; 3% in cash to act on dislocations."],
      [fa.FaFileInvoiceDollar, "Debt sustainability", "Fiscal stimulus and new war debt weigh on US public finances; some European governments, France in particular, are under pressure.",
        "No long-dated government bonds; the core sits in 3–7 year US Treasuries."],
    ];
    const lx = MX, lw = 6.1, ax = lx + lw + 0.1, rx = ax + 0.55, rw = W - MX - rx;
    s.addText("RISK", { x: lx, y: 1.65, w: 2, h: 0.3, fontSize: 11, bold: true, color: ORANGE, charSpacing: 2, fontFace: FONT, margin: 0, isTextBox: true });
    s.addText("PORTFOLIO RESPONSE", { x: rx, y: 1.65, w: 4, h: 0.3, fontSize: 11, bold: true, color: NAVY, charSpacing: 2, fontFace: FONT, margin: 0, isTextBox: true });
    for (let i = 0; i < R.length; i++) {
      const [ic, t, d, resp] = R[i];
      const y = 2.05 + i * 1.5, h = 1.3;
      card(s, lx, y, lw, h, TINT, "risk" + i);
      await iconCircle(s, ic, lx + 0.25, y + 0.3, 0.6, ORANGE);
      s.addText(t, { x: lx + 1.05, y: y + 0.1, w: lw - 1.25, h: 0.36, fontSize: 13.5, bold: true, color: NAVY, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
      s.addText(d, { x: lx + 1.05, y: y + 0.47, w: lw - 1.25, h: 0.78, fontSize: 11, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
      s.addImage({ data: await icon(fa.FaArrowRight, ORANGE), x: ax + 0.1, y: y + h / 2 - 0.17, w: 0.34, h: 0.34 });
      card(s, rx, y, rw, h, LIGHT, "resp" + i);
      s.addText(resp, { x: rx + 0.3, y, w: rw - 0.6, h, fontSize: 12.5, color: NAVY, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
    }
    source(s, "Sources: Banque Syz Investment Conclusions, Nov 2026 (major risks, scenarios); Syz Earnings Pulse, 23 Nov 2026 (funding gap, 10-year yield as of 16 Nov).");
  }

  // =========================== 12. NEXT STEPS + DISCLAIMER ===========================
  {
    const s = base("Next steps", "From proposal to a portfolio that works for you", "Risks and next steps");
    const N = [
      ["Review together", "Discuss the proposal and confirm your objectives, horizon and Moderate profile."],
      ["Onboarding", "Complete account opening and the suitability and appropriateness documentation."],
      ["Implementation", "Invest the USD 400,000 at the target weights, in one step or in stages."],
      ["Ongoing monitoring", "Regular reviews with your advisor and rebalancing as our house view evolves."],
    ];
    const lw = 6.0;
    N.forEach(([t, d], i) => {
      const y = 1.8 + i * 1.18;
      s.addShape(pres.shapes.OVAL, { x: MX, y, w: 0.62, h: 0.62, fill: { color: ORANGE }, line: { color: ORANGE } });
      s.addText(String(i + 1), { x: MX, y, w: 0.62, h: 0.62, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle", fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(t, { x: MX + 0.85, y: y - 0.02, w: lw - 0.85, h: 0.34, fontSize: 15, bold: true, color: NAVY, fontFace: FONT, margin: 0, isTextBox: true });
      s.addText(d, { x: MX + 0.85, y: y + 0.32, w: lw - 0.85, h: 0.6, fontSize: 12, color: SLATE, fontFace: FONT, margin: 0, valign: "top", isTextBox: true });
    });
    const rx = 7.0, rw = W - MX - rx;
    card(s, rx, 1.75, rw, 4.95, LIGHT, "disclaimer");
    s.addText([
      T("Important information", { bold: true, color: ORANGE, fontSize: 13, breakLine: true }),
      T("This document is for information purposes only. It does not constitute an offer or a personalised recommendation to buy or sell a financial instrument, and does not replace the suitability assessment carried out before any investment.", { breakLine: true }),
      T("Market views and figures reflect Banque Syz research as of November 2026 and may change without notice. Third-party data have been obtained from sources believed to be reliable but have not been independently verified.", { breakLine: true }),
      T("Past performance is not a reliable indicator of future results. The value of investments and the income from them can fall as well as rise, and you may get back less than you invest. Exchange-rate movements may affect the value of investments.", { breakLine: true }),
      T("Nothing in this document constitutes investment, legal, accounting or tax advice. Before investing, please read the prospectus, key information document and factsheet of each instrument."),
    ], { x: rx + 0.3, y: 1.9, w: rw - 0.6, h: 4.7, fontSize: 11, color: SLATE, fontFace: FONT, margin: 0, valign: "top", paraSpaceAfter: 8, isTextBox: true });
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
