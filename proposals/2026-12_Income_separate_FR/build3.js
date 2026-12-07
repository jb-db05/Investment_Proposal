// One income-focused proposal per deck (French). Usage: node build3.js <out.pptx> <A|B>
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "proposals.pptx";
const LANG = "fr";
const PID = (process.argv[3] || "A").toUpperCase();
const FR = LANG === "fr";
const L = (en, fr) => (FR ? fr : en);
const HERE = __dirname;

// ---------- Brand ----------
const NAVY = "202945", SLATE = "4B5F80", ORANGE = "FF6C0E", AMBER = "FFA400", GOLD = "FFC545";
const MINT = "3BAF90", MAUVE = "AC5D85", LILAC = "7C83C7", LIGHT = "F3F4F7", TINT = "FFF1E6", GREY = "6B7385", WHITE = "FFFFFF";
const FONT = "Nunito Sans";
const THEME = {
  name: "Syz Proposals", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: NAVY, lt1: WHITE, dk2: SLATE, lt2: LIGHT, accent1: ORANGE, accent2: AMBER, accent3: NAVY,
    accent4: MINT, accent5: MAUVE, accent6: GOLD, hlink: ORANGE, folHlink: SLATE },
};

// ---------- Formatting ----------
const fmt = (n) => Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, "'");
const pct = (x, d = 0) => { const s = x.toFixed(d); return (FR ? s.replace(".", ",") : s) + "%"; };
const usdN = (n) => "USD " + fmt(n);

// ---------- Asset classes ----------
const C = {
  cash: { n: L("Cash & money market", "Liquidités & monétaire"), c: GOLD },
  corp: { n: L("Corporate bonds", "Obligations d'entreprise"), c: NAVY },
  sp:   { n: L("Structured products", "Produits structurés"), c: LILAC },
  eq:   { n: L("High-dividend equities", "Actions à haut dividende"), c: ORANGE },
  alt:  { n: L("Alternative investments", "Investissements alternatifs"), c: MINT },
  gold: { n: L("Gold", "Or"), c: MAUVE },
};
const ORDER = ["corp", "eq", "sp", "alt", "cash", "gold"];

// ---------- Instruments ----------
// dist: "etf" = distributing ETF class (from the ETF Selection List); "tbc" = distributing class to confirm;
//       "cpn" = coupon; "mm" = money market (income accrues, not counted); "none" = no income expected.
// y = indicative distribution yield used as an assumption (% p.a.).
const I = {
  mm:    { k: "cash", name: "SYZ AM Liquidity Management USD", isin: "CH0345888363", dist: "mm", y: 0 },
  sdig:  { k: "corp", name: "iShares USD Short Duration Corp Bond UCITS ETF", isin: "IE00BCRY5Y77", dist: "etf", y: 4.75 },
  vduc:  { k: "corp", name: "Vanguard USD Corporate 1–3 Year Bond UCITS ETF", isin: "IE00BDD48R20", dist: "etf", y: 4.5 },
  flot:  { k: "corp", name: "iShares USD Floating Rate Bond UCITS ETF", isin: "IE00BZ048462", dist: "etf", y: 4.5 },
  hq32:  { k: "corp", name: "Syz USD High Quality Credit 2032", isin: "CH1378948991", dist: "tbc", y: 5.25 },
  ihyu:  { k: "corp", name: "iShares USD High Yield Corp Bond UCITS ETF", isin: "IE00B4PY7Y77", dist: "etf", y: 7.0 },
  bnyhy: { k: "corp", name: "BNY Mellon Global Short-Dated High Yield Bond", isin: "IE00BD5CTV53", dist: "tbc", y: 7.0 },
  emcr:  { k: "corp", name: "iShares J.P. Morgan USD EM Corp Bond UCITS ETF", isin: "IE00B6TLBW47", dist: "etf", y: 6.25 },
  nbem:  { k: "corp", name: "Neuberger Berman Short Duration EM Debt", isin: "IE00BDZRXR46", dist: "tbc", y: 6.25 },
  sp1:   { k: "sp", name: L("Structured product no. 1 (USD coupon note)", "Produit structuré n°1 (note à coupon USD)"), isin: L("to be selected", "à sélectionner"), dist: "cpn", y: 8.0 },
  sp2:   { k: "sp", name: L("Structured product no. 2 (USD coupon note)", "Produit structuré n°2 (note à coupon USD)"), isin: L("to be selected", "à sélectionner"), dist: "cpn", y: 8.0 },
  sp3:   { k: "sp", name: L("Structured product no. 3 (USD coupon note)", "Produit structuré n°3 (note à coupon USD)"), isin: L("to be selected", "à sélectionner"), dist: "cpn", y: 8.0 },
  udvd:  { k: "eq", name: "SPDR S&P US Dividend Aristocrats UCITS ETF", isin: "IE00B6YX5D40", dist: "etf", y: 2.5 },
  vhyd:  { k: "eq", name: "Vanguard FTSE All-World High Dividend Yield UCITS ETF", isin: "IE00B8GKDB10", dist: "etf", y: 3.0 },
  iedy:  { k: "eq", name: "iShares EM Dividend UCITS ETF", isin: "IE00B652H904", dist: "etf", y: 5.5 },
  infr:  { k: "eq", name: "iShares Global Infrastructure UCITS ETF", isin: "IE00B1FZS467", dist: "etf", y: 3.0 },
  idup:  { k: "eq", name: "iShares US Property Yield UCITS ETF", isin: "IE00B1FZSF77", dist: "etf", y: 3.5 },
  cat:   { k: "alt", name: "Leadenhall CAT Bond Fund", isin: "IE00BYTQ6H57", dist: "tbc", y: 7.0 },
  unc:   { k: "alt", name: "Syz Capital Uncorrelated USD", isin: "LU0303831415", dist: "none", y: 0 },
  gold:  { k: "gold", name: "WisdomTree Physical Swiss Gold", isin: "JE00B588CD74", dist: "none", y: 0 },
};
const DIST = {
  etf: L("Distributing", "Distribution"), tbc: L("Dist. class TBC", "Dist. à confirmer"), cpn: L("Coupon", "Coupon"),
  mm: L("Money market", "Monétaire"), none: L("No income", "Sans revenu"),
};

const PORTS = [
  { id: "A", total: 400000, title: "Portefeuille de revenu · USD 400'000", amtTxt: "USD 400'000",
    lines: [["mm", 3], ["sdig", 16], ["vduc", 10], ["hq32", 10], ["ihyu", 8], ["emcr", 8], ["sp1", 5], ["sp2", 5], ["udvd", 12], ["vhyd", 10], ["infr", 3], ["cat", 8], ["gold", 2]] },
  { id: "B", total: 1000000, title: "Portefeuille de revenu · USD 1'000'000", amtTxt: "USD 1'000'000",
    lines: [["mm", 3], ["sdig", 12], ["vduc", 8], ["flot", 5], ["hq32", 9], ["ihyu", 6], ["bnyhy", 4], ["emcr", 5], ["nbem", 3],
      ["sp1", 4], ["sp2", 3], ["sp3", 3], ["udvd", 9], ["vhyd", 8], ["iedy", 3], ["infr", 3], ["idup", 2], ["cat", 5], ["unc", 3], ["gold", 2]] },
];
for (const p of PORTS) {
  const s = p.lines.reduce((a, l) => a + l[1], 0);
  if (s !== 100) throw new Error(p.id + " sums to " + s);
  p.rows = p.lines.map(([k, w]) => { const ins = I[k]; const amt = (p.total * w) / 100; return { ...ins, w, amt, inc: (amt * ins.y) / 100 }; });
  p.income = p.rows.reduce((a, r) => a + r.inc, 0);
  p.byClass = {};
  for (const k of ORDER) {
    const rs = p.rows.filter((r) => r.k === k);
    p.byClass[k] = { w: rs.reduce((a, r) => a + r.w, 0), inc: rs.reduce((a, r) => a + r.inc, 0) };
  }
}
for (const k of ORDER) if (PORTS[0].byClass[k].w !== PORTS[1].byClass[k].w) throw new Error("class weights differ: " + k);
const P = PORTS.find((p) => p.id === PID);
const FEE = 0.9; // bank fees, % p.a. of portfolio value (approximation given by the adviser)
P.fee = (P.total * FEE) / 100; P.net = P.income - P.fee;
const PA = P;
const ALLOC = ORDER.map((k) => [k, P.byClass[k].w]);
console.log(PID, "gross", Math.round(P.income), "fee", P.fee, "net", Math.round(P.net));

// ---------- Helpers ----------
async function icon(Comp, color = WHITE, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
}
const LOGO = path.join(HERE, "syz_logo.png");
const W = 13.333, H = 7.5, MX = 0.6, CW = W - 2 * MX;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Proposition de portefeuille de revenu – " + P.amtTxt;
pres.author = "Banque Syz";
pres.company = "Banque Syz";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.defineSlideMaster({
  title: "CONTENT", background: { color: WHITE },
  objects: [
    { image: { path: LOGO, x: 12.15, y: 0.35, w: 0.62, h: 0.56 } },
    { text: { text: L("Banque Syz  |  Portfolio proposals  |  December 2026  |  Private & confidential", "Banque Syz  |  Proposition de portefeuille  |  Décembre 2026  |  Privé & confidentiel"),
      options: { x: MX, y: 7.0, w: 9, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, margin: 0 } } },
  ],
  slideNumber: { x: 12.33, y: 7.0, w: 0.4, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, align: "right" },
});
pres.defineSlideMaster({ title: "COVER", background: { color: WHITE }, objects: [] });

const T = (text, o = {}) => ({ text, options: o });
const txt = (s, text, o) => s.addText(text, { fontFace: FONT, margin: 0, isTextBox: true, ...o });
function base(title, kicker, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  txt(s, title, { x: MX, y: 0.4, w: 11.2, h: 0.7, fontSize: 28, bold: true, color: ORANGE, valign: "middle" });
  if (kicker) txt(s, kicker, { x: MX, y: 1.1, w: 11.2, h: 0.4, fontSize: 14, color: SLATE, valign: "middle" });
  return s;
}
const note = (s, t, y = 6.62) => txt(s, t, { x: MX, y, w: CW, h: 0.3, fontSize: 9, italic: true, color: GREY });
const shadow = () => ({ type: "outer", color: "1F2937", opacity: 0.12, blur: 8, offset: 2, angle: 90 });
const card = (s, x, y, w, h, fill = LIGHT, name) =>
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { color: fill }, shadow: shadow(), objectName: name });
const box = (s, x, y, w, h, fill) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: fill }, line: { color: fill } });
async function iconCircle(s, Comp, x, y, d, bg = ORANGE, fg = WHITE) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg } });
  const pad = d * 0.26;
  s.addImage({ data: await icon(Comp, fg), x: x + pad, y: y + pad, w: d - 2 * pad, h: d - 2 * pad });
}
const ASSUMP = "Rendements de distribution indicatifs retenus par hypothèse, non garantis. Ils s'entendent après les frais internes des fonds, mais avant les frais de la banque (~0,9% par an) et avant impôts. Intérêts monétaires, or et Syz Capital Uncorrelated non comptés.";
const NETTXT = "Net = distributions estimées moins les frais de la banque d'environ 0,9% par an sur la valeur du portefeuille (valeur supposée constante). Avant impôts. Non garanti.";

(async () => {
  // =========================== 1. COVER ===========================
  const S1 = "Introduction", S2 = "Vision des marchés", S3 = "La proposition", S4 = "Revenus";
  pres.addSection({ title: S1 });
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: S1 });
    s.addImage({ path: path.join(HERE, "rowing.jpg"), x: W / 2, y: 0, w: W / 2, h: H, sizing: { type: "cover", w: W / 2, h: H } });
    s.addImage({ path: LOGO, x: 0.85, y: 0.9, w: 1.6, h: 1.44 });
    txt(s, [T("Proposition de", { color: "FF8A00", breakLine: true }), T("portefeuille de revenu", { color: ORANGE })],
      { x: 0.85, y: 3.25, w: 5.7, h: 1.15, fontSize: 30, bold: true, valign: "bottom" });
    txt(s, "Portefeuille USD modéré", { x: 0.85, y: 4.45, w: 5.7, h: 0.42, fontSize: 18, bold: true, color: SLATE });
    txt(s, P.amtTxt, { x: 0.85, y: 4.87, w: 5.7, h: 0.42, fontSize: 18, bold: true, color: SLATE });
    txt(s, "Décembre 2026", { x: 0.85, y: 5.5, w: 5.6, h: 0.3, fontSize: 13, color: SLATE });
  }

  // =========================== 2. AT A GLANCE ===========================
  {
    const s = base("Un objectif : un revenu régulier", `La proposition en un coup d'œil, pour ${P.amtTxt}`, S1);
    const kp = [
      [usdN(P.income), "distributions estimées par an, avant frais", NAVY, LIGHT],
      ["– " + usdN(P.fee), "frais de la banque, environ 0,9% par an", SLATE, LIGHT],
      [usdN(P.net), "revenu net estimé par an, avant impôts", ORANGE, TINT],
      ["≈ " + usdN(P.net / 12), "net par mois en moyenne", ORANGE, TINT],
    ];
    const tw = 3.75, th = 1.55;
    kp.forEach(([v, l, col, fill], i) => {
      const x = MX + (i % 2) * (tw + 0.25), y = 1.8 + Math.floor(i / 2) * (th + 0.25);
      card(s, x, y, tw, th, fill, "kpi" + i);
      txt(s, v, { x: x + 0.3, y: y + 0.25, w: tw - 0.6, h: 0.6, fontSize: 26, bold: true, color: col });
      txt(s, l, { x: x + 0.3, y: y + 0.88, w: tw - 0.6, h: 0.5, fontSize: 12, color: SLATE, valign: "top" });
    });
    txt(s, [T("Rendement estimé : ", { color: SLATE }), T(pct((P.income / P.total) * 100, 1) + " brut", { bold: true, color: NAVY }),
      T("  →  ", { color: SLATE }), T(pct((P.net / P.total) * 100, 1) + " net de frais", { bold: true, color: ORANGE }),
      T(`   ·   ${P.lines.length} positions`, { color: SLATE })], { x: MX, y: 5.5, w: 2 * tw + 0.25, h: 0.45, fontSize: 14, valign: "middle" });
    const rx = MX + 2 * tw + 0.65, rw = W - MX - rx;
    txt(s, "Caractéristiques", { x: rx, y: 1.8, w: rw, h: 0.4, fontSize: 16, bold: true, color: NAVY });
    const pts = [
      [fa.FaHandHoldingUsd, "Classes de parts distributives", "Les revenus sont versés sur le compte, pas réinvestis."],
      [fa.FaUniversity, "Obligations d'entreprise", "Pas d'emprunts d'État ; échéances courtes à moyennes, duration de 5 ans au plus."],
      [fa.FaChartLine, "Actions à haut dividende", "Des sociétés qui versent des dividendes, aux États-Unis et dans le monde."],
      [fa.FaFileContract, "10% en produits structurés", "Visant des coupons d'environ 8% par an en USD."],
    ];
    for (let i = 0; i < pts.length; i++) {
      const y = 2.35 + i * 1.03;
      await iconCircle(s, pts[i][0], rx, y, 0.5);
      txt(s, pts[i][1], { x: rx + 0.68, y: y - 0.04, w: rw - 0.68, h: 0.34, fontSize: 12.5, bold: true, color: NAVY, valign: "middle" });
      txt(s, pts[i][2], { x: rx + 0.68, y: y + 0.3, w: rw - 0.68, h: 0.6, fontSize: 11, color: SLATE, valign: "top" });
    }
    note(s, NETTXT);
  }

  // =========================== 3. FIVE PILLARS ===========================
  pres.addSection({ title: S2 });
  {
    const s = base(L("Our market view: the five allocation pillars", "Notre vision : les cinq piliers d'allocation"),
      L("Banque Syz Investment Committee, November 2026", "Comité d'investissement de la Banque Syz, novembre 2026"), S2);
    const P = [
      [fa.FaGlobeAmericas, L("Macro cycle", "Cycle macro"), L("Neutral", "Neutre"), AMBER,
        L("Business cycle intact but cooling. Energy prices and higher rates are slowing parts of the economy.", "Le cycle reste intact mais ralentit. Les prix de l'énergie et la hausse des taux freinent une partie de l'économie.")],
      [fa.FaTint, L("Liquidity", "Liquidité"), L("Moderately negative", "Modérément négatif"), ORANGE,
        L("Monetary policy, lending standards and financial conditions are now neutral to mildly restrictive.", "Politique monétaire, conditions de crédit et conditions financières sont désormais neutres à légèrement restrictives.")],
      [fa.FaChartBar, L("Earnings growth", "Croissance des bénéfices"), L("Positive", "Positif"), MINT,
        L("2026 earnings growth expectations rose to +34.8% in the US and +24.1% in Europe; 2027 revised up.", "Croissance attendue des bénéfices 2026 relevée à +34,8% aux États-Unis et +24,1% en Europe ; 2027 revue à la hausse.")],
      [fa.FaBalanceScale, L("Valuations", "Valorisations"), L("Positive", "Positif"), MINT,
        L("US forward P/E has compressed sharply in a year; Europe, Japan and EM trade at or below averages.", "Le P/E prévisionnel américain s'est nettement contracté en un an ; Europe, Japon et émergents sous leurs moyennes.")],
      [fa.FaCompass, L("Market factors", "Facteurs de marché"), L("Neutral", "Neutre"), AMBER,
        L("Trend, technical and sentiment signals have weakened: pillar downgraded to neutral.", "Les signaux de tendance, techniques et de sentiment se sont affaiblis : pilier abaissé à neutre.")],
    ];
    const cw = 2.25, gap = (CW - 5 * cw) / 4, y = 1.8, h = 3.85;
    for (let i = 0; i < P.length; i++) {
      const [ic, name, status, col, t] = P[i];
      const x = MX + i * (cw + gap);
      card(s, x, y, cw, h, LIGHT, "pillar" + i);
      await iconCircle(s, ic, x + 0.22, y + 0.25, 0.6, NAVY);
      txt(s, name, { x: x + 0.22, y: y + 0.95, w: cw - 0.4, h: 0.5, fontSize: 14.5, bold: true, color: NAVY, valign: "middle" });
      box(s, x + 0.22, y + 1.5, cw - 0.44, 0.36, col);
      txt(s, status, { x: x + 0.22, y: y + 1.5, w: cw - 0.44, h: 0.36, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
      txt(s, t, { x: x + 0.22, y: y + 2.0, w: cw - 0.4, h: 1.8, fontSize: 12, color: SLATE, valign: "top" });
    }
    box(s, MX, 5.85, CW, 0.62, NAVY);
    txt(s, [T(L("House view:  ", "House view :  "), { bold: true, color: GOLD }),
      T(L("neutral equities  ·  moderate underweight fixed income (favour 1–10y)  ·  overweight cash and gold  ·  neutral hedge funds",
        "actions neutres  ·  obligations en légère sous-pondération (préférence 1–10 ans)  ·  surpondération liquidités et or  ·  hedge funds neutres"), { color: WHITE })],
      { x: MX + 0.3, y: 5.85, w: CW - 0.6, h: 0.62, fontSize: 12, valign: "middle" });
  }

  // =========================== 4. SCENARIOS ===========================
  {
    const s = base(L("2027: moderation is our base case", "2027 : la modération, notre scénario central"),
      L("Growth and inflation should cool, but volatility is back", "Croissance et inflation devraient ralentir, mais la volatilité est de retour"), S2);
    txt(s, L("Syz Macro Clock: 2027 scenario probabilities", "Horloge macro Syz : probabilités des scénarios 2027"), { x: MX, y: 1.75, w: 6.6, h: 0.35, fontSize: 14, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, [{ name: "P", labels: [L("Moderation (base case)", "Modération (scénario central)"), L("Overheating to recession", "Surchauffe puis récession"), L("Slowdown", "Ralentissement"), L("Stagflationary trap", "Piège stagflationniste")], values: [45, 25, 20, 10] }], {
      x: MX, y: 2.1, w: 6.6, h: 3.1, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [ORANGE, SLATE, SLATE, SLATE], barGapWidthPct: 45,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 12, catAxisLabelFontFace: FONT, catAxisLineShow: false,
      valAxisHidden: true, valAxisMaxVal: 55, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    });
    txt(s, [T(L("Moderation (45%): ", "Modération (45%) : "), { bold: true, color: NAVY }), T(L("growth still good but slowing, headline inflation easing. ", "croissance encore solide mais en ralentissement, inflation globale en repli. "), { color: SLATE }),
      T(L("Main alternative (25%): ", "Principale alternative (25%) : "), { bold: true, color: NAVY }), T(L("sticky inflation forces central banks to tighten hard.", "une inflation tenace pousse les banques centrales à durcir fortement."), { color: SLATE })],
      { x: MX, y: 5.3, w: 6.6, h: 0.9, fontSize: 11.5, valign: "top" });
    const rx = 7.65, rw = W - MX - rx;
    txt(s, L("Q3 earnings: strong season, sharp sell-off", "Résultats du T3 : bonne saison, forte correction"), { x: rx, y: 1.75, w: rw, h: 0.35, fontSize: 14, bold: true, color: NAVY });
    const st = [[L("+31.9%", "+31,9%"), L("S&P 500 Q3 earnings growth, year on year", "Croissance des bénéfices du S&P 500 au T3, sur un an")], ["84%", L("of companies beat earnings estimates", "des entreprises ont battu les attentes de bénéfices")],
      [L("18.3x", "18,3x"), L("forward P/E, vs 19.8x 5-year average", "P/E prévisionnel, contre 19,8x en moyenne sur 5 ans")], [L("5.13%", "5,13%"), L("US 10-year Treasury yield (16 Nov)", "Rendement du Trésor américain à 10 ans (16 nov.)")]];
    const tw = (rw - 0.25) / 2;
    st.forEach(([v, l], i) => {
      const x = rx + (i % 2) * (tw + 0.25), y = 2.2 + Math.floor(i / 2) * 1.42;
      card(s, x, y, tw, 1.25, TINT, "stat" + i);
      txt(s, v, { x: x + 0.2, y: y + 0.1, w: tw - 0.4, h: 0.55, fontSize: 26, bold: true, color: ORANGE });
      txt(s, l, { x: x + 0.2, y: y + 0.64, w: tw - 0.4, h: 0.55, fontSize: 11, color: NAVY, valign: "top" });
    });
    box(s, rx, 5.1, rw, 1.2, NAVY);
    txt(s, [T(L("For these portfolios: ", "Pour ces portefeuilles : "), { bold: true, color: GOLD }),
      T(L("with US 10-year yields above 5%, today's rates make it possible to build a meaningful income stream with short-to-medium maturities, without taking on long duration.",
        "avec un 10 ans américain au-dessus de 5%, les taux actuels permettent de construire un revenu significatif sur des échéances courtes à moyennes, sans prendre de duration longue."), { color: WHITE })],
      { x: rx + 0.25, y: 5.1, w: rw - 0.5, h: 1.2, fontSize: 11.5, valign: "middle" });
  }

  // =========================== 5. ALLOCATION ===========================
  pres.addSection({ title: S3 });
  {
    const s = base("Une allocation construite pour le revenu",
      "Six blocs, chacun avec un rôle précis", S3);
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Alloc", labels: ALLOC.map(([k]) => C[k].n), values: ALLOC.map(([, w]) => w) }], {
      x: MX, y: 1.7, w: 4.9, h: 4.8, holeSize: 62, chartColors: ALLOC.map(([k]) => C[k].c), showLegend: false, showValue: false, showPercent: false, dataBorder: { pt: 2, color: WHITE },
    });
    txt(s, [T(L("Income", "Revenu"), { fontSize: 13, color: SLATE, breakLine: true }), T(L("first", "d'abord"), { fontSize: 24, bold: true, color: NAVY })],
      { x: MX + 1.2, y: 3.6, w: 2.5, h: 1.0, align: "center", valign: "middle" });
    const desc = {
      corp: L("Investment grade, high yield and EM corporate bonds; duration ≤ 5 years", "Investment grade, high yield et émergents ; duration ≤ 5 ans"),
      eq: L("US dividend aristocrats and global high-dividend stocks", "Aristocrates du dividende US et actions mondiales à haut dividende"),
      sp: L("USD coupon notes targeting about 8% a year", "Notes à coupon en USD visant environ 8% par an"),
      alt: L("Catastrophe bonds and uncorrelated strategies", "Obligations catastrophe et stratégies décorrélées"),
      cash: L("Liquidity buffer", "Coussin de liquidité"),
      gold: L("Physical gold, our preferred hedge", "Or physique, notre couverture privilégiée"),
    };
    const rx = 5.9, rw = W - MX - rx;
    txt(s, L("Weight", "Poids"), { x: rx + 4.55, y: 1.6, w: 0.85, h: 0.3, fontSize: 10, bold: true, color: GREY, align: "right" });
    txt(s, L("Share of income", "Part du revenu"), { x: rx + 5.5, y: 1.6, w: rw - 5.5, h: 0.3, fontSize: 10, bold: true, color: GREY, align: "right" });
    ALLOC.forEach(([k, w], i) => {
      const y = 1.95 + i * 0.78;
      const share = (PA.byClass[k].inc / PA.income) * 100;
      box(s, rx, y + 0.1, 0.22, 0.22, C[k].c);
      txt(s, C[k].n, { x: rx + 0.4, y, w: 4.15, h: 0.36, fontSize: 14, bold: true, color: NAVY, valign: "middle" });
      txt(s, desc[k], { x: rx + 0.4, y: y + 0.35, w: 4.15, h: 0.32, fontSize: 10.5, color: SLATE, valign: "top" });
      txt(s, w + "%", { x: rx + 4.55, y, w: 0.85, h: 0.36, fontSize: 17, bold: true, color: k === "cash" ? "B88600" : C[k].c, align: "right", valign: "middle" });
      txt(s, share < 0.5 ? "–" : pct(share), { x: rx + 5.5, y, w: rw - 5.5, h: 0.36, fontSize: 17, bold: true, color: GREY, align: "right", valign: "middle" });
      if (i < ALLOC.length - 1) s.addShape(pres.shapes.LINE, { x: rx, y: y + 0.72, w: rw, h: 0, line: { color: "E3E6ED", width: 0.75 } });
    });
    note(s, "Part du revenu : part de chaque bloc dans les distributions estimées. " + ASSUMP, 6.55);
  }

  // =========================== 6. HOUSE VIEW -> PORTFOLIOS ===========================
  {
    const s = base("De notre house view au portefeuille",
      L("How the income focus fits with the Investment Committee's convictions", "Comment l'orientation revenu s'inscrit dans les convictions du Comité d'investissement"), S3);
    const hdr = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 12 } });
    const rows = [
      [L("Bonds", "Obligations"), L("Govies 1–10y neutral; corporates neutral, preference for shorter maturities", "Emprunts d'État 1–10 ans neutres ; crédit neutre, préférence pour les échéances courtes"),
        L("Corporate bonds instead of government bonds for more income; short to medium maturities", "Crédit d'entreprise plutôt qu'emprunts d'État pour plus de revenu ; échéances courtes à moyennes")],
      [L("High yield & EM", "High yield & émergents"), L("Neutral; short maturities, selected issuers", "Neutre ; échéances courtes, émetteurs sélectionnés"),
        L("Diversified ETFs and short-duration funds from the Syz lists", "ETF diversifiés et fonds à duration courte des listes Syz")],
      [L("Equities", "Actions"), L("Neutral; avoid concentration", "Neutre ; éviter la concentration"),
        L("High-dividend and dividend-growth stocks, broadly diversified", "Actions à haut dividende et à dividende croissant, largement diversifiées")],
      [L("Structured products", "Produits structurés"), L("No explicit house view", "Pas de position explicite de la house view"),
        L("10% maximum, coupons of about 8% a year in USD; diversified by issuer and underlying", "10% au maximum, coupons d'environ 8% par an en USD ; diversifiés par émetteur et sous-jacent")],
      [L("Alternatives", "Alternatifs"), L("Hedge funds neutral, kept as diversifiers", "Hedge funds neutres, conservés comme diversifiant"),
        L("Catastrophe bonds: income that does not depend on markets", "Obligations catastrophe : un revenu indépendant des marchés")],
      [L("Gold & USD", "Or & USD"), L("Gold overweight; USD positive near term", "Or surpondéré ; USD positif à court terme"),
        L("2% physical gold; everything in USD", "2% d'or physique ; tout en USD")],
    ];
    const data = [[hdr(L("Asset class", "Classe d'actifs")), hdr(L("Syz house view, November 2026", "House view Syz, novembre 2026")), hdr("Dans la proposition")]];
    rows.forEach((r, i) => {
      const fill = { color: i % 2 ? WHITE : LIGHT };
      data.push([{ text: r[0], options: { bold: true, color: NAVY, fill } }, { text: r[1], options: { color: SLATE, fill } }, { text: r[2], options: { color: NAVY, fill } }]);
    });
    s.addTable(data, { x: MX, y: 1.75, w: CW, colW: [2.3, 4.6, 5.233], fontSize: 11.5, fontFace: FONT, rowH: 0.66, valign: "middle", margin: [0.04, 0.12, 0.04, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
  }

  // =========================== 7-8. HOLDINGS ===========================
  for (const p of [P]) {
    const s = base("Les positions et leurs distributions", L(`${p.lines.length} positions with distributing share classes, and their estimated annual distributions`, `${P.amtTxt} · ${p.lines.length} positions en classes de parts distributives, avec leurs distributions annuelles estimées`), S3);
    const big = p.lines.length > 15;
    const fs = big ? 9.5 : 10.5, rh = big ? 0.212 : 0.29;
    const hdr = (t, a = "left") => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, align: a, valign: "middle" } });
    const hdrO = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: ORANGE }, align: "right", valign: "middle" } });
    const data = [[hdr(L("Asset class", "Classe d'actifs")), hdr("Instrument"), hdr(L("Income type", "Type de revenu")), hdr(L("Weight", "Poids"), "right"),
      hdr(L("Amount (USD)", "Montant (USD)"), "right"), hdrO("Distribution estimée (%/an)*"), hdrO("Distribution estimée (USD/an)*")]];
    let prev = null;
    p.rows.forEach((r, i) => {
      const fill = { color: i % 2 ? WHITE : LIGHT }, fillO = { color: i % 2 ? "FFF8F1" : TINT };
      const first = r.k !== prev; prev = r.k;
      data.push([
        { text: first ? C[r.k].n : "", options: { color: C[r.k].c === GOLD ? "B88600" : C[r.k].c, bold: true, fill } },
        { text: r.name, options: { color: NAVY, bold: true, fill } },
        { text: DIST[r.dist], options: { color: r.dist === "tbc" ? ORANGE : SLATE, fill } },
        { text: r.w + "%", options: { color: NAVY, bold: true, align: "right", fill } },
        { text: fmt(r.amt), options: { color: NAVY, align: "right", fill } },
        { text: r.y ? pct(r.y, 2) : "–", options: { color: NAVY, align: "right", fill: fillO } },
        { text: r.inc ? fmt(r.inc) : "–", options: { color: NAVY, bold: true, align: "right", fill: fillO } },
      ]);
    });
    const tf = { color: NAVY }, to = { color: ORANGE };
    data.push([{ text: "Total", options: { bold: true, color: WHITE, fill: tf } }, { text: `${p.lines.length} positions`, options: { bold: true, color: WHITE, fill: tf } },
      { text: "", options: { fill: tf } },
      { text: "100%", options: { bold: true, color: WHITE, align: "right", fill: tf } }, { text: fmt(p.total), options: { bold: true, color: WHITE, align: "right", fill: tf } },
      { text: pct((p.income / p.total) * 100, 2), options: { bold: true, color: WHITE, align: "right", fill: to } }, { text: fmt(p.income), options: { bold: true, color: WHITE, align: "right", fill: to } }]);
    s.addTable(data, { x: MX, y: 1.6, w: CW, colW: [2.0, 4.45, 1.6, 0.7, 1.1, 1.3, 1.383], fontSize: fs, fontFace: FONT, rowH: rh, valign: "middle", margin: [0.01, 0.08, 0.01, 0.08], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    note(s, "* " + ASSUMP);
  }

  // =========================== 8. GROSS TO NET ===========================
  pres.addSection({ title: S4 });
  {
    const s = base("Du brut au net : ce que vous recevez", "Les distributions sont-elles avant ou après frais ? Réponse en trois étapes, sur une année", S4);
    // manual waterfall (shapes), scale on gross
    const x0 = MX + 0.2, bw = 1.55, gap = 0.75, yb = 5.75, hmax = 3.3, sc = hmax / P.income;
    const bars = [
      ["Distributions estimées", P.income, 0, NAVY, usdN(P.income)],
      ["Frais de la banque (~0,9%)", P.fee, P.net, ORANGE, "– " + usdN(P.fee)],
      ["Revenu net estimé", P.net, 0, MINT, usdN(P.net)],
    ];
    bars.forEach(([lab, v, b0, col, vt], i) => {
      const x = x0 + i * (bw + gap), h = v * sc, y = yb - (b0 + v) * sc;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: bw, h, fill: { color: col }, line: { color: col } });
      txt(s, vt, { x: x - 0.3, y: y - 0.42, w: bw + 0.6, h: 0.36, fontSize: 15, bold: true, color: col === MINT ? "2E8C73" : col, align: "center", valign: "bottom" });
      txt(s, lab, { x: x - 0.3, y: yb + 0.08, w: bw + 0.6, h: 0.5, fontSize: 11.5, bold: true, color: NAVY, align: "center", valign: "top" });
      if (i < 2) s.addShape(pres.shapes.LINE, { x: x + bw, y: yb - (i === 0 ? P.net : P.net) * sc, w: gap, h: 0, line: { color: GREY, width: 1, dashType: "dash" } });
    });
    s.addShape(pres.shapes.LINE, { x: x0 - 0.1, y: yb, w: 3 * bw + 2 * gap + 0.2, h: 0, line: { color: "C9CED8", width: 1 } });
    const rx = 7.35, rw = W - MX - rx;
    const st = [
      [NAVY, "1. Frais des fonds : déjà déduits", "Les fonds et ETF prélèvent leurs frais internes avant de verser leurs distributions. Les montants estimés en tiennent donc déjà compte, en règle générale."],
      [ORANGE, "2. Frais de la banque : à déduire", `Environ 0,9% par an de la valeur du portefeuille, soit ≈ ${usdN(P.fee)} par an (≈ ${usdN(P.fee / 4)} par trimestre).`],
      [MINT, "3. Impôts : non déduits", "Retenues à la source et impôt sur le revenu selon votre pays de résidence ne sont pas inclus dans le revenu net."],
    ];
    st.forEach(([c, t, d], i) => {
      const y = 1.75 + i * 1.5;
      card(s, rx, y, rw, 1.32, i === 2 ? TINT : LIGHT, "step" + i);
      box(s, rx, y, 0.12, 1.32, c);
      txt(s, t, { x: rx + 0.35, y: y + 0.12, w: rw - 0.55, h: 0.38, fontSize: 13.5, bold: true, color: NAVY, valign: "middle" });
      txt(s, d, { x: rx + 0.35, y: y + 0.52, w: rw - 0.55, h: 0.75, fontSize: 11.5, color: SLATE, valign: "top" });
    });
    note(s, `Rendement estimé : ${pct((P.income / P.total) * 100, 2)} avant frais de la banque, ${pct((P.net / P.total) * 100, 2)} après. ` + NETTXT, 6.55);
  }

  // =========================== 9. QUARTERLY SCHEDULE 2027 ===========================
  {
    const s = base("Échéancier 2027, trimestre par trimestre", "Ce qui devrait arriver sur le compte, par source, puis après frais (en USD)", S4);
    const Q = ["T1 2027", "T2 2027", "T3 2027", "T4 2027"];
    const src = ["corp", "sp", "eq", "alt"];
    const q4 = (v) => [0, 1, 2, 3].map((j) => Math.round((v * (j + 1)) / 4) - Math.round((v * j) / 4)); // quarters that add up exactly
    const H_ = (t, a = "right", f = NAVY) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: f }, align: a } });
    const data = [[H_("Source", "left"), ...Q.map((q) => H_(q)), H_("Année 2027", "right", ORANGE)]];
    src.forEach((k, i) => {
      const v = P.byClass[k].inc, fill = { color: i % 2 ? WHITE : LIGHT };
      data.push([{ text: C[k].n, options: { bold: true, color: C[k].c, fill } }, ...q4(v).map((x) => ({ text: fmt(x), options: { color: NAVY, align: "right", fill } })),
        { text: fmt(v), options: { color: NAVY, bold: true, align: "right", fill } }]);
    });
    const row = (lab, vals, tot, o) => [{ text: lab, options: { bold: true, ...o } }, ...vals.map((v) => ({ text: v, options: { align: "right", ...o } })), { text: tot, options: { bold: true, align: "right", ...o } }];
    data.push(row("Distributions estimées (brut)", q4(P.income).map(fmt), fmt(P.income), { color: NAVY, bold: true, fill: { color: "E3E6ED" } }));
    data.push(row("Frais de la banque (~0,9%)", q4(P.fee).map((x) => "– " + fmt(x)), "– " + fmt(P.fee), { color: ORANGE, fill: { color: WHITE } }));
    data.push(row("Revenu net estimé", q4(P.net).map(fmt), fmt(P.net), { color: WHITE, bold: true, fill: { color: ORANGE } }));
    data.push(row("Revenu net cumulé", Q.map((_, j) => fmt(Math.round((P.net * (j + 1)) / 4))), fmt(P.net), { color: ORANGE, bold: true, fill: { color: TINT } }));
    s.addTable(data, { x: MX, y: 1.7, w: CW, colW: [3.533, 1.7, 1.7, 1.7, 1.7, 1.8], fontSize: 12, fontFace: FONT, rowH: 0.4, valign: "middle", margin: [0.03, 0.12, 0.03, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    card(s, MX, 5.55, CW, 0.85, LIGHT, "howto");
    txt(s, [T("Comment le lire : ", { bold: true, color: NAVY }),
      T(`chaque trimestre, environ ${usdN(P.income / 4)} de distributions arrivent sur le compte ; une fois les frais de la banque prélevés, il reste environ ${usdN(P.net / 4)}, soit ≈ ${usdN(P.net / 12)} par mois en moyenne.`, { color: SLATE })],
      { x: MX + 0.3, y: 5.55, w: CW - 0.6, h: 0.85, fontSize: 12.5, valign: "middle" });
    note(s, "Montants répartis à parts égales par trimestre : selon l'instrument, les versements sont mensuels, trimestriels, semestriels ou annuels, et le calendrier exact sera confirmé à la mise en œuvre. " + NETTXT, 6.5);
  }

  // =========================== 10. FIVE-YEAR PROJECTION ===========================
  {
    const s = base("Projection sur 5 ans : brut et net", "Les distributions estimées chaque année, avant et après les frais de la banque (en USD)", S4);
    const years = [2027, 2028, 2029, 2030, 2031];
    const lblFmt = '0","0"k"';
    s.addChart(pres.charts.BAR, [
      { name: "Distributions estimées (avant frais)", labels: years.map(String), values: years.map(() => Math.round(P.income / 100)) },
      { name: "Revenu net (après frais ~0,9%)", labels: years.map(String), values: years.map(() => Math.round(P.net / 100)) },
    ], {
      x: MX, y: 1.65, w: 7.4, h: 3.55, barDir: "col", barGrouping: "clustered", chartColors: [NAVY, ORANGE], barGapWidthPct: 55, barOverlapPct: -5,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: lblFmt, dataLabelColor: NAVY, dataLabelFontSize: 10.5, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 12, catAxisLabelFontFace: FONT, valAxisHidden: true, valAxisMinVal: 0,
      valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: true, legendPos: "t", legendFontSize: 11, legendColor: NAVY, legendFontFace: FONT,
    });
    const H_ = (t, a = "right") => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, align: a } });
    const r = (lab, f, o) => [{ text: lab, options: { bold: true, ...o } }, ...years.map((_, j) => ({ text: f(j), options: { align: "right", ...o } }))];
    const data = [[H_("USD", "left"), ...years.map((y) => H_(String(y)))],
      r("Avant frais", () => fmt(P.income), { color: NAVY, fill: { color: LIGHT } }),
      r("Frais (~0,9%)", () => "– " + fmt(P.fee), { color: SLATE, fill: { color: WHITE } }),
      r("Net", () => fmt(P.net), { color: ORANGE, bold: true, fill: { color: TINT } }),
      r("Net cumulé", (j) => fmt(P.net * (j + 1)), { color: WHITE, bold: true, fill: { color: ORANGE } })];
    s.addTable(data, { x: MX, y: 5.3, w: 7.4, colW: [1.65, 1.15, 1.15, 1.15, 1.15, 1.15], fontSize: 10.5, fontFace: FONT, rowH: 0.24, valign: "middle", margin: [0.01, 0.08, 0.01, 0.08], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    const rx = 8.4, rw = W - MX - rx;
    card(s, rx, 1.7, rw, 2.2, TINT, "cum");
    txt(s, "Sur 5 ans, revenu net cumulé estimé", { x: rx + 0.3, y: 1.9, w: rw - 0.6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    txt(s, "≈ " + usdN(P.net * 5), { x: rx + 0.3, y: 2.3, w: rw - 0.6, h: 0.65, fontSize: 30, bold: true, color: ORANGE });
    txt(s, `contre ≈ ${usdN(P.income * 5)} avant frais, soit ≈ ${pct(((P.net * 5) / P.total) * 100, 0)} du capital investi`, { x: rx + 0.3, y: 3.0, w: rw - 0.6, h: 0.7, fontSize: 12, color: SLATE, valign: "top" });
    txt(s, "Ce que suppose cette projection", { x: rx, y: 4.15, w: rw, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const hyp = ["Des rendements de distribution constants, ce qui ne sera pas le cas.", "Des produits structurés renouvelés à des coupons similaires.",
      "Une valeur du portefeuille constante pour le calcul des frais.", "Des montants avant impôts ; les distributions ne sont pas réinvesties."];
    txt(s, hyp.map((h, i) => T(h, { bullet: true, breakLine: i < hyp.length - 1 })), { x: rx, y: 4.5, w: rw, h: 1.9, fontSize: 11.5, color: SLATE, valign: "top", paraSpaceAfter: 4 });
    note(s, "Étiquettes du graphique en milliers d'USD. Projection indicative, non garantie.", 6.62);
  }

  // =========================== 11. STRUCTURED PRODUCTS ===========================
  {
    const s = base(L("Structured products: about 8% a year, under conditions", "Produits structurés : environ 8% par an, sous conditions"),
      "10% du portefeuille, pour relever le revenu sans laisser un risque dominer", S4);
    txt(s, L("How a coupon note works", "Comment fonctionne une note à coupon"), { x: MX, y: 1.75, w: 6, h: 0.38, fontSize: 15, bold: true, color: NAVY });
    const steps = [
      [L("You invest in USD", "Vous investissez en USD"), L("The note is issued by a bank for a set term, often 1 to 3 years, and linked to one or more underlyings (indices or stocks).", "La note est émise par une banque pour une durée fixée, souvent 1 à 3 ans, et liée à un ou plusieurs sous-jacents (indices ou actions).")],
      [L("You receive coupons", "Vous recevez des coupons"), L("Coupons of about 8% a year are paid monthly or quarterly, as long as the conditions set at the start are met.", "Des coupons d'environ 8% par an sont versés mensuellement ou trimestriellement, tant que les conditions fixées au départ sont respectées.")],
      [L("At maturity", "À l'échéance"), L("Capital is repaid if the underlyings have not fallen below a protection barrier; otherwise, part of the capital can be lost.", "Le capital est remboursé si les sous-jacents ne sont pas passés sous une barrière de protection ; sinon, une partie du capital peut être perdue.")],
    ];
    steps.forEach(([t, d], i) => {
      const y = 2.25 + i * 1.25;
      s.addShape(pres.shapes.OVAL, { x: MX, y, w: 0.55, h: 0.55, fill: { color: LILAC }, line: { color: LILAC } });
      txt(s, String(i + 1), { x: MX, y, w: 0.55, h: 0.55, fontSize: 16, bold: true, color: WHITE, align: "center", valign: "middle" });
      txt(s, t, { x: MX + 0.75, y: y - 0.03, w: 5.4, h: 0.34, fontSize: 13.5, bold: true, color: NAVY, valign: "middle" });
      txt(s, d, { x: MX + 0.75, y: y + 0.32, w: 5.4, h: 0.8, fontSize: 11.5, color: SLATE, valign: "top" });
    });
    const rx = 7.2, rw = W - MX - rx;
    card(s, rx, 1.75, rw, 2.0, TINT, "sp-num");
    txt(s, "Dans la proposition", { x: rx + 0.3, y: 1.9, w: rw - 0.6, h: 0.32, fontSize: 13, bold: true, color: NAVY });
    {
      const n = P.rows.filter((r) => r.k === "sp");
      const amt = n.reduce((a, r) => a + r.amt, 0), inc = n.reduce((a, r) => a + r.inc, 0);
      txt(s, [T(`${n.length} notes, ${usdN(amt)} au total`, { bold: true, color: NAVY, fontSize: 15, breakLine: true }),
        T(`≈ ${usdN(inc)} de coupons par an, soit ≈ ${usdN(inc / 4)} par trimestre`, { color: ORANGE, bold: true, breakLine: true }),
        T("Émetteurs et sous-jacents diversifiés, à sélectionner au moment de l'investissement.", { color: SLATE })], { x: rx + 0.3, y: 2.3, w: rw - 0.6, h: 1.35, fontSize: 12, valign: "top", paraSpaceAfter: 4 });
    }
    txt(s, L("What to keep in mind", "Ce qu'il faut garder à l'esprit"), { x: rx, y: 4.0, w: rw, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const risks = [
      L("The coupon is not guaranteed and the capital is at risk.", "Le coupon n'est pas garanti et le capital est à risque."),
      L("Exposure to the credit risk of the issuing bank.", "Exposition au risque de crédit de la banque émettrice."),
      L("Early redemption is possible: coupons then stop and the amount must be reinvested.", "Un remboursement anticipé est possible : les coupons s'arrêtent et le montant doit être réinvesti."),
      L("Limited liquidity before maturity.", "Liquidité limitée avant l'échéance."),
    ];
    txt(s, risks.map((r, i) => T(r, { bullet: true, breakLine: i < risks.length - 1 })), { x: rx, y: 4.4, w: rw, h: 2.1, fontSize: 11.5, color: SLATE, valign: "top", paraSpaceAfter: 5 });
  }

  // =========================== 12. RISKS & HOW TO READ THE FIGURES ===========================
  {
    const s = base(L("How to read these income figures", "Comment lire ces chiffres de revenu"),
      L("Realistic orders of magnitude, not promises", "Des ordres de grandeur réalistes, pas des promesses"), S4);
    const R = [
      [fa.FaChartLine, L("Yields move", "Les rendements évoluent"), L("Fund distributions follow interest rates and credit spreads. If rates fall, income from new investments falls too.", "Les distributions des fonds suivent les taux et les spreads de crédit. Si les taux baissent, le revenu des nouveaux investissements baisse aussi.")],
      [fa.FaCoins, L("Dividends are not fixed", "Les dividendes ne sont pas fixes"), L("Companies can cut dividends in a downturn, and equity prices can fall.", "Les entreprises peuvent réduire leurs dividendes en cas de crise, et le cours des actions peut baisser.")],
      [fa.FaFileContract, L("Coupons are conditional", "Les coupons sont conditionnels"), L("Structured product coupons depend on the underlyings and on the issuer.", "Les coupons des produits structurés dépendent des sous-jacents et de l'émetteur.")],
      [fa.FaUniversity, L("Credit risk replaces government risk", "Le risque de crédit remplace le risque d'État"), L("Corporate bonds pay more than government bonds because some issuers can default; we diversify widely and keep maturities short.", "Les obligations d'entreprise paient plus que les emprunts d'État car certains émetteurs peuvent faire défaut ; nous diversifions largement et gardons des échéances courtes.")],
      [fa.FaReceipt, "Brut, net et impôts", "Les frais des fonds sont déjà déduits ; le net déduit aussi ~0,9% de frais de la banque. Les impôts ne sont pas déduits."],
      [fa.FaSearchDollar, L("Next step: precise figures", "Prochaine étape : des chiffres précis"), L("Before implementation, we replace each assumption with the instrument's latest published yield and payment calendar.", "Avant la mise en œuvre, nous remplaçons chaque hypothèse par le dernier rendement publié et le calendrier de paiement de chaque instrument.")],
    ];
    const cw = (CW - 0.3) / 2;
    for (let i = 0; i < R.length; i++) {
      const [ic, t, d] = R[i];
      const x = MX + (i % 2) * (cw + 0.3), y = 1.75 + Math.floor(i / 2) * 1.6, last = i === R.length - 1;
      card(s, x, y, cw, 1.4, last ? TINT : LIGHT, "read" + i);
      await iconCircle(s, ic, x + 0.25, y + 0.3, 0.6, last ? ORANGE : NAVY);
      txt(s, t, { x: x + 1.05, y: y + 0.15, w: cw - 1.3, h: 0.38, fontSize: 13.5, bold: true, color: NAVY, valign: "middle" });
      txt(s, d, { x: x + 1.05, y: y + 0.55, w: cw - 1.3, h: 0.78, fontSize: 11.5, color: SLATE, valign: "top" });
    }
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
