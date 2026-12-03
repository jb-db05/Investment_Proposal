// Proposition de portefeuille — USD 400'000, profil Modéré (version française)
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "proposition.pptx";
const HERE = __dirname;

// ---------- Charte ----------
const NAVY = "202945", SLATE = "4B5F80", ORANGE = "FF6C0E", AMBER = "FFA400", GOLD = "FFC545";
const MINT = "3BAF90", MAUVE = "AC5D85", LIGHT = "F3F4F7", TINT = "FFF1E6", GREY = "6B7385", WHITE = "FFFFFF";
const FONT = "Nunito Sans";
const THEME = {
  name: "Syz Proposition", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: NAVY, lt1: WHITE, dk2: SLATE, lt2: LIGHT, accent1: ORANGE, accent2: AMBER, accent3: NAVY,
    accent4: MINT, accent5: MAUVE, accent6: GOLD, hlink: ORANGE, folHlink: SLATE },
};

// ---------- Données du portefeuille ----------
const TOTAL = 400000;
const HOLDINGS = [
  ["Liquidités & marché monétaire", "Syz AM Money Market USD", "CH0345888363", 3],
  ["Obligations d'État", "iShares US Government Bond 3–7Y ETF", "IE00B3VWN393", 25],
  ["Obligations Investment Grade", "iMGP US Core Plus Fund", "LU0970691159", 20],
  ["Obligations émergentes", "Neuberger Short Duration EM", "IE00BTKH9Z19", 10],
  ["Obligations High Yield", "BNY Mellon Short Duration High Yield", "IE00BD5CV864", 6],
  ["Actions américaines", "iShares Core S&P 500 ETF", "IE00B5BMR087", 13],
  ["Actions américaines", "Xtrackers S&P 500 Equal Weight", "IE00BLNMYC90", 7],
  ["Actions mondiales", "Syz Core Equities Certificate", "CH0410022534", 5],
  ["Investissements alternatifs", "Syz Capital Uncorrelated USD", "LU0303831415", 9],
  ["Matières premières", "WisdomTree Metals ETF", "JE00B588CD74", 2],
];
const CLASSES = [
  ["Obligations", 61, NAVY],
  ["Actions", 25, ORANGE],
  ["Investissements alternatifs", 9, MINT],
  ["Liquidités & monétaire", 3, GOLD],
  ["Matières premières", 2, MAUVE],
];
if (HOLDINGS.reduce((s, h) => s + h[3], 0) !== 100) throw new Error("positions != 100");
if (CLASSES.reduce((s, c) => s + c[1], 0) !== 100) throw new Error("classes != 100");
const fmt = (n) => Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, "'");
const pctTxt = (x, d = 0) => x.toFixed(d).replace(".", ",") + "%";
const usd = (pct) => "USD " + fmt((TOTAL * pct) / 100);
const amt = (pct) => fmt((TOTAL * pct) / 100);

// ---------- Outils ----------
async function icon(Comp, color = WHITE, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
const LOGO = path.join(HERE, "syz_logo.png");
const W = 13.333, H = 7.5, MX = 0.6, CW = W - 2 * MX;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Proposition de portefeuille – USD 400'000 – Modéré";
pres.author = "Banque Syz";
pres.company = "Banque Syz";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: WHITE },
  objects: [
    { image: { path: LOGO, x: 12.15, y: 0.35, w: 0.62, h: 0.56 } },
    { text: { text: "Banque Syz  |  Proposition de portefeuille  |  Décembre 2026  |  Privé & confidentiel",
      options: { x: MX, y: 7.0, w: 9, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, margin: 0 } } },
  ],
  slideNumber: { x: 12.33, y: 7.0, w: 0.4, h: 0.3, fontSize: 9, color: GREY, fontFace: FONT, align: "right" },
  placeholders: [],
});
pres.defineSlideMaster({ title: "COVER", background: { color: WHITE }, objects: [] });

function base(title, kicker, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { x: MX, y: 0.4, w: 11.2, h: 0.7, fontSize: 28, bold: true, color: ORANGE, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
  if (kicker) s.addText(kicker, { x: MX, y: 1.1, w: 11.2, h: 0.4, fontSize: 14, color: SLATE, fontFace: FONT, margin: 0, valign: "middle", isTextBox: true });
  return s;
}
function note(s, text, y = 6.62) {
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
const txt = (s, text, o) => s.addText(text, { fontFace: FONT, margin: 0, isTextBox: true, ...o });

(async () => {
  // =========================== 1. COUVERTURE ===========================
  pres.addSection({ title: "Introduction" });
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: "Introduction" });
    s.addImage({ path: path.join(HERE, "rowing.jpg"), x: W / 2, y: 0, w: W / 2, h: H, sizing: { type: "cover", w: W / 2, h: H } });
    s.addImage({ path: LOGO, x: 0.85, y: 0.9, w: 1.6, h: 1.44 });
    txt(s, [T("Proposition de", { color: "FF8A00", breakLine: true }), T("portefeuille", { color: ORANGE })],
      { x: 0.85, y: 3.25, w: 5.6, h: 1.15, fontSize: 30, bold: true, valign: "bottom" });
    txt(s, "Portefeuille USD modéré · USD 400'000", { x: 0.85, y: 4.45, w: 5.6, h: 0.45, fontSize: 18, bold: true, color: SLATE });
    txt(s, "Préparé pour notre client", { x: 0.85, y: 5.1, w: 5.6, h: 0.3, fontSize: 13, color: SLATE });
    txt(s, "Décembre 2026", { x: 0.85, y: 5.52, w: 5.6, h: 0.3, fontSize: 13, color: SLATE });
  }

  // =========================== 2. EN BREF ===========================
  {
    const s = base("La proposition en bref", "Un portefeuille USD équilibré : le revenu d'abord, une croissance mesurée, une vraie diversification", "Introduction");
    const tiles = [["USD 400'000", "Montant investi"], ["Modéré", "Profil d'investissement"], ["10", "Positions, toutes en USD"], ["≤ 5 ans", "Duration cible des obligations"]];
    tiles.forEach(([v, l], i) => {
      const x = MX + (i % 2) * 2.95, y = 1.8 + Math.floor(i / 2) * 2.0;
      card(s, x, y, 2.75, 1.75, LIGHT, "tile" + i);
      txt(s, v, { x: x + 0.25, y: y + 0.3, w: 2.3, h: 0.7, fontSize: 24, bold: true, color: NAVY });
      txt(s, l, { x: x + 0.25, y: y + 1.0, w: 2.3, h: 0.5, fontSize: 13, color: SLATE });
    });

    const rx = 6.9, rw = W - MX - rx;
    txt(s, "Les objectifs du portefeuille", { x: rx, y: 1.8, w: rw, h: 0.4, fontSize: 17, bold: true, color: NAVY });
    const rows = [
      [fa.FaHandHoldingUsd, "Générer un revenu régulier", "61% en obligations, ancrées sur les bons du Trésor américain et le crédit court, avec une duration de 5 ans au plus (voir page 9)."],
      [fa.FaChartLine, "Participer à la croissance des actions", "25% en actions : cœur S&P 500, poche équipondérée pour limiter la concentration sur les méga-caps, et actions mondiales Syz."],
      [fa.FaShieldAlt, "Amortir les baisses de marché", "9% en alternatifs décorrélés, 2% en métaux et 3% en marché monétaire pour la liquidité."],
    ];
    for (let i = 0; i < rows.length; i++) {
      const y = 2.4 + i * 1.18;
      await iconCircle(s, rows[i][0], rx, y, 0.62);
      txt(s, rows[i][1], { x: rx + 0.85, y: y - 0.02, w: rw - 0.85, h: 0.35, fontSize: 15, bold: true, color: NAVY });
      txt(s, rows[i][2], { x: rx + 0.85, y: y + 0.33, w: rw - 0.85, h: 0.72, fontSize: 12, color: SLATE, valign: "top" });
    }

    let x = MX; const by = 5.95, bh = 0.32;
    CLASSES.forEach(([n, p, c]) => {
      const w = (CW * p) / 100;
      s.addShape(pres.shapes.RECTANGLE, { x, y: by, w, h: bh, fill: { color: c }, line: { color: WHITE, width: 1 } });
      x += w;
    });
    txt(s, CLASSES.map(([n, p, c], i) => [T("■ ", { color: c, fontSize: 12 }), T(`${n} ${p}%`, { color: NAVY, fontSize: 11.5, bold: i === 0 }), T(i < CLASSES.length - 1 ? "      " : "", {})]).flat(),
      { x: MX, y: by + 0.4, w: CW, h: 0.3 });
  }

  // =========================== 3. CINQ PILIERS ===========================
  pres.addSection({ title: "Notre vision des marchés" });
  {
    const s = base("Notre vision : les cinq piliers d'allocation", "Comité d'investissement de la Banque Syz, novembre 2026", "Notre vision des marchés");
    const P = [
      [fa.FaGlobeAmericas, "Cycle macro", "Neutre", AMBER, "Le cycle reste intact mais ralentit. Les prix de l'énergie et la hausse des taux freinent une partie de l'économie."],
      [fa.FaTint, "Liquidité", "Modérément négatif", ORANGE, "Politique monétaire, conditions de crédit et conditions financières sont désormais neutres à légèrement restrictives."],
      [fa.FaChartBar, "Croissance des bénéfices", "Positif", MINT, "Croissance attendue des bénéfices 2026 relevée à +34,8% aux États-Unis et +24,1% en Europe ; 2027 revue à la hausse."],
      [fa.FaBalanceScale, "Valorisations", "Positif", MINT, "Le P/E prévisionnel américain s'est nettement contracté en un an ; Europe, Japon et émergents sous leurs moyennes."],
      [fa.FaCompass, "Facteurs de marché", "Neutre", AMBER, "Les signaux de tendance, techniques et de sentiment se sont affaiblis : pilier abaissé à neutre."],
    ];
    const cw = 2.25, gap = (CW - 5 * cw) / 4, y = 1.8, h = 3.85;
    for (let i = 0; i < P.length; i++) {
      const [ic, name, status, col, t] = P[i];
      const x = MX + i * (cw + gap);
      card(s, x, y, cw, h, LIGHT, "pillar" + i);
      await iconCircle(s, ic, x + 0.22, y + 0.25, 0.6, NAVY);
      txt(s, name, { x: x + 0.22, y: y + 0.95, w: cw - 0.4, h: 0.5, fontSize: 14.5, bold: true, color: NAVY, valign: "middle" });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.22, y: y + 1.5, w: cw - 0.44, h: 0.36, rectRadius: 0.08, fill: { color: col }, line: { color: col } });
      txt(s, status, { x: x + 0.22, y: y + 1.5, w: cw - 0.44, h: 0.36, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
      txt(s, t, { x: x + 0.22, y: y + 2.0, w: cw - 0.4, h: 1.8, fontSize: 12, color: SLATE, valign: "top" });
    }
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: MX, y: 5.85, w: CW, h: 0.62, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    txt(s, [T("House view :  ", { bold: true, color: GOLD }), T("actions neutres  ·  obligations en légère sous-pondération (préférence 1–10 ans)  ·  surpondération liquidités et or  ·  hedge funds neutres", { color: WHITE })],
      { x: MX + 0.3, y: 5.85, w: CW - 0.6, h: 0.62, fontSize: 12, valign: "middle" });
  }

  // =========================== 4. SCÉNARIOS ===========================
  {
    const s = base("2027 : la modération, notre scénario central", "Croissance et inflation devraient ralentir, mais la volatilité est de retour", "Notre vision des marchés");
    txt(s, "Horloge macro Syz : probabilités des scénarios 2027", { x: MX, y: 1.75, w: 6.6, h: 0.35, fontSize: 14, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, [{ name: "Probabilité", labels: ["Modération (scénario central)", "Surchauffe puis récession", "Ralentissement", "Piège stagflationniste"], values: [45, 25, 20, 10] }], {
      x: MX, y: 2.1, w: 6.6, h: 3.1, barDir: "bar", catAxisOrientation: "maxMin",
      chartColors: [ORANGE, SLATE, SLATE, SLATE], barGapWidthPct: 45,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 12, catAxisLabelFontFace: FONT, catAxisLineShow: false,
      valAxisHidden: true, valAxisMaxVal: 55, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    });
    txt(s, [
      T("Modération (45%) : ", { bold: true, color: NAVY }), T("croissance encore solide mais en ralentissement, inflation globale en repli. ", { color: SLATE }),
      T("Principale alternative (25%) : ", { bold: true, color: NAVY }), T("une inflation tenace pousse les banques centrales à durcir fortement.", { color: SLATE }),
    ], { x: MX, y: 5.3, w: 6.6, h: 0.9, fontSize: 11.5, valign: "top" });

    const rx = 7.65, rw = W - MX - rx;
    txt(s, "Résultats du T3 : bonne saison, forte correction", { x: rx, y: 1.75, w: rw, h: 0.35, fontSize: 14, bold: true, color: NAVY });
    const st = [["+31,9%", "Croissance des bénéfices du S&P 500 au T3, sur un an"], ["84%", "des entreprises ont battu les attentes de bénéfices"], ["18,3x", "P/E prévisionnel, contre 19,8x en moyenne sur 5 ans"], ["5,13%", "Rendement du Trésor américain à 10 ans (16 nov.)"]];
    const tw = (rw - 0.25) / 2;
    st.forEach(([v, l], i) => {
      const x = rx + (i % 2) * (tw + 0.25), y = 2.2 + Math.floor(i / 2) * 1.42;
      card(s, x, y, tw, 1.25, TINT, "stat" + i);
      txt(s, v, { x: x + 0.2, y: y + 0.1, w: tw - 0.4, h: 0.55, fontSize: 26, bold: true, color: ORANGE });
      txt(s, l, { x: x + 0.2, y: y + 0.64, w: tw - 0.4, h: 0.55, fontSize: 11, color: NAVY, valign: "top" });
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: 5.1, w: rw, h: 1.2, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    txt(s, [T("Pour ce portefeuille : ", { bold: true, color: GOLD }), T("les bénéfices soutiennent les actions, mais la hausse des taux et le coût du financement des investissements dans l'IA accroissent la volatilité. Nous gardons des actions mesurées et sécurisons des rendements sur des échéances courtes à moyennes.", { color: WHITE })],
      { x: rx + 0.25, y: 5.1, w: rw - 0.5, h: 1.2, fontSize: 11.5, valign: "middle" });
  }

  // =========================== 5. HOUSE VIEW -> PORTEFEUILLE ===========================
  pres.addSection({ title: "Le portefeuille" });
  {
    const s = base("De notre house view à votre portefeuille", "Comment chaque conviction du Comité d'investissement se traduit dans la proposition", "Le portefeuille");
    const hdr = (t) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, fontSize: 12 } });
    const rows = [
      ["Obligations d'État", "Neutre sur les emprunts d'État de 1 à 10 ans ; sous-pondération au-delà de 10 ans", "25% en bons du Trésor américain 3–7 ans ; pas d'emprunts d'État longs"],
      ["Crédit d'entreprise", "Neutre, avec une nette préférence pour les échéances courtes, surtout en high yield", "20% en obligations américaines core plus ; 6% en high yield court"],
      ["Dette émergente", "Neutre ; privilégier les échéances courtes et moyennes d'émetteurs sélectionnés", "10% en dette émergente à duration courte"],
      ["Actions", "Neutre ; combiner indices pondérés par la capitalisation et équipondérés pour éviter la concentration", "13% S&P 500, 7% S&P 500 équipondéré, 5% actions mondiales Syz"],
      ["Hedge funds", "Neutre ; conserver les hedge funds comme diversifiant", "9% Syz Capital Uncorrelated"],
      ["Matières premières", "Matières premières neutres ; or surpondéré comme couverture contre la dépréciation monétaire", "2% en ETF métaux"],
      ["Dollar américain", "Positif à court terme (écarts de taux, valeur refuge)", "Monnaie de référence USD ; toutes les positions en USD"],
    ];
    const data = [[hdr("Classe d'actifs"), hdr("House view Syz, novembre 2026"), hdr("Traduction dans le portefeuille")]];
    rows.forEach((r, i) => {
      const fill = { color: i % 2 ? WHITE : LIGHT };
      data.push([{ text: r[0], options: { bold: true, color: NAVY, fill } }, { text: r[1], options: { color: SLATE, fill } }, { text: r[2], options: { color: NAVY, fill } }]);
    });
    s.addTable(data, { x: MX, y: 1.75, w: CW, colW: [2.3, 5.1, 4.733], fontSize: 11.5, fontFace: FONT, rowH: 0.6, valign: "middle", margin: [0.04, 0.12, 0.04, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
  }

  // =========================== 6. ALLOCATION ===========================
  {
    const s = base("Allocation stratégique", "Cinq blocs, pondérés pour un profil de risque modéré", "Le portefeuille");
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Allocation", labels: CLASSES.map((c) => c[0]), values: CLASSES.map((c) => c[1]) }], {
      x: MX, y: 1.7, w: 5.2, h: 4.9, holeSize: 62, chartColors: CLASSES.map((c) => c[2]), showLegend: false, showValue: false, showPercent: false,
      dataBorder: { pt: 2, color: WHITE },
    });
    txt(s, [T("USD", { fontSize: 14, color: SLATE, breakLine: true }), T("400'000", { fontSize: 28, bold: true, color: NAVY })],
      { x: MX + 1.35, y: 3.65, w: 2.5, h: 1.0, align: "center", valign: "middle" });

    const rx = 6.4, rw = W - MX - rx;
    const desc = {
      "Obligations": "Trésor américain, core plus, émergents et high yield, tous courts à moyens",
      "Actions": "Grandes capitalisations américaines, équipondéré et actions mondiales Syz",
      "Investissements alternatifs": "Stratégie hedge fund peu corrélée aux marchés",
      "Liquidités & monétaire": "Coussin de liquidité et réserve pour saisir des opportunités",
      "Matières premières": "Métaux, couverture contre l'inflation et la dépréciation monétaire",
    };
    CLASSES.forEach(([n, p, c], i) => {
      const y = 1.8 + i * 0.95;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: y + 0.12, w: 0.22, h: 0.22, rectRadius: 0.04, fill: { color: c }, line: { color: c } });
      txt(s, n, { x: rx + 0.4, y, w: 3.9, h: 0.42, fontSize: 15, bold: true, color: NAVY, valign: "middle" });
      txt(s, desc[n], { x: rx + 0.4, y: y + 0.4, w: 3.95, h: 0.4, fontSize: 11, color: SLATE, valign: "top" });
      txt(s, p + "%", { x: rx + 4.6, y, w: 1.13, h: 0.42, fontSize: 20, bold: true, color: c === GOLD ? "B88600" : c, align: "right", valign: "middle" });
      txt(s, usd(p), { x: rx + 4.6, y: y + 0.4, w: 1.13, h: 0.38, fontSize: 11, color: SLATE, align: "right", valign: "top" });
      if (i < CLASSES.length - 1) s.addShape(pres.shapes.LINE, { x: rx, y: y + 0.86, w: rw, h: 0, line: { color: "E3E6ED", width: 0.75 } });
    });
  }

  // =========================== 7. POSITIONS ===========================
  {
    const s = base("Positions proposées", "Dix positions liquides, toutes libellées en dollars américains", "Le portefeuille");
    const hdr = (t, align = "left") => ({ text: t, options: { bold: true, color: WHITE, fill: { color: NAVY }, align } });
    const data = [[hdr("Classe d'actifs"), hdr("Instrument"), hdr("ISIN"), hdr("Poids", "right"), hdr("Montant (USD)", "right")]];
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
    s.addTable(data, { x: MX, y: 1.72, w: CW, colW: [2.9, 4.2, 2.0, 1.2, 1.833], fontSize: 12, fontFace: FONT, rowH: 0.39, valign: "middle", margin: [0.03, 0.12, 0.03, 0.12], border: { type: "solid", color: "E3E6ED", pt: 0.75 } });
    note(s, "Montants indicatifs, calculés sur un investissement de USD 400'000 aux pondérations cibles, avant frais et arrondis aux unités négociables.");
  }

  // =========================== 8. OBLIGATIONS ===========================
  {
    const s = base("Obligations : 61%, avec une duration courte", "Un revenu de qualité issu de quatre sources complémentaires, pour une duration cible de 5 ans au plus", "Le portefeuille");
    card(s, MX, 1.75, 4.9, 1.55, TINT, "fi-stat");
    txt(s, "61%", { x: MX + 0.3, y: 1.9, w: 2.1, h: 0.8, fontSize: 40, bold: true, color: ORANGE });
    txt(s, usd(61), { x: MX + 0.3, y: 2.7, w: 2.2, h: 0.4, fontSize: 13, color: NAVY });
    txt(s, [T("≤ 5 ans", { bold: true, fontSize: 22, color: NAVY, breakLine: true }), T("duration cible", { fontSize: 12, color: SLATE })],
      { x: MX + 2.6, y: 1.95, w: 2.1, h: 1.1, valign: "middle" });
    s.addChart(pres.charts.BAR, [{ name: "Poids", labels: ["Trésor US 3–7 ans", "US Core Plus", "Émergents courts", "High yield court"], values: [25, 20, 10, 6] }], {
      x: MX, y: 3.5, w: 4.9, h: 2.9, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [NAVY], barGapWidthPct: 50,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', dataLabelColor: NAVY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 11, catAxisLabelFontFace: FONT, catAxisLineShow: false,
      valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 32, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: "Poids dans le portefeuille total", titleFontSize: 12, titleColor: SLATE, titleFontFace: FONT,
    });
    const F = [
      ["iShares US Government Bond 3–7Y ETF", 25, "Ancrage de qualité : bons du Trésor américain à moyen terme, en ligne avec notre vue neutre sur les emprunts d'État de 1 à 10 ans."],
      ["iMGP US Core Plus Fund", 20, "Fonds obligataire américain à gestion active : un cœur investment grade, avec la flexibilité d'ajouter du rendement."],
      ["Neuberger Short Duration EM", 10, "Dette émergente à échéances courtes, conforme à notre préférence pour les maturités courtes et moyennes."],
      ["BNY Mellon Short Duration High Yield", 6, "Portage high yield sur des échéances courtes, limitant la sensibilité aux taux et aux spreads de crédit."],
    ];
    const rx = 5.85, rw = W - MX - rx;
    F.forEach(([n, p, d], i) => {
      const y = 1.75 + i * 1.18;
      card(s, rx, y, rw, 1.02, LIGHT, "fi" + i);
      txt(s, n, { x: rx + 0.25, y: y + 0.1, w: rw - 1.5, h: 0.36, fontSize: 13.5, bold: true, color: NAVY, valign: "middle" });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx + rw - 1.1, y: y + 0.12, w: 0.85, h: 0.32, rectRadius: 0.08, fill: { color: NAVY }, line: { color: NAVY } });
      txt(s, p + "%", { x: rx + rw - 1.1, y: y + 0.12, w: 0.85, h: 0.32, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle" });
      txt(s, d, { x: rx + 0.25, y: y + 0.48, w: rw - 0.5, h: 0.5, fontSize: 11.5, color: SLATE, valign: "top" });
    });
    txt(s, "Pourquoi une duration courte : avec un 10 ans américain au-dessus de 5%, les échéances courtes captent les rendements actuels tout en limitant les variations de prix.",
      { x: rx, y: 6.48, w: rw, h: 0.45, fontSize: 10.5, italic: true, color: SLATE, valign: "top" });
  }

  // =========================== 9. COUPONS & FLUX ===========================
  {
    const s = base("Coupons et flux annuels : que peut-on attendre ?", "Une question légitime, à laquelle des fonds ne permettent pas de répondre au dollar près", "Le portefeuille");
    const lx = MX, lw = 5.9;
    txt(s, "Pourquoi la réponse n'est pas immédiate", { x: lx, y: 1.75, w: lw, h: 0.38, fontSize: 15, bold: true, color: NAVY });
    const R = [
      [fa.FaLayerGroup, "Des fonds, pas des obligations en direct", "Chaque fonds détient des centaines d'obligations : il n'y a ni coupon fixe, ni calendrier de paiement unique."],
      [fa.FaSyncAlt, "Capitalisation ou distribution", "Selon la classe de parts, les coupons sont réinvestis dans le fonds ou versés sur le compte."],
      [fa.FaChartLine, "Un rendement qui évolue", "Le rendement des fonds varie avec les taux et les spreads ; les distributions ne sont pas garanties."],
      [fa.FaPercentage, "Coupon ≠ rendement", "Le coupon moyen des obligations détenues peut différer du rendement à l'échéance, selon leur prix d'achat."],
    ];
    for (let i = 0; i < R.length; i++) {
      const y = 2.3 + i * 1.12;
      await iconCircle(s, R[i][0], lx, y, 0.55, NAVY);
      txt(s, R[i][1], { x: lx + 0.75, y: y - 0.04, w: lw - 0.75, h: 0.34, fontSize: 13.5, bold: true, color: NAVY, valign: "middle" });
      txt(s, R[i][2], { x: lx + 0.75, y: y + 0.3, w: lw - 0.75, h: 0.66, fontSize: 11.5, color: SLATE, valign: "top" });
    }

    const rx = 6.85, rw = W - MX - rx;
    const basePct = 61 + 3, baseAmt = (TOTAL * basePct) / 100;
    txt(s, "Notre estimation : un ordre de grandeur", { x: rx, y: 1.75, w: rw, h: 0.38, fontSize: 15, bold: true, color: NAVY });
    txt(s, [T("Base de calcul : ", { bold: true, color: NAVY }), T(`poches obligataire et monétaire, USD ${fmt(baseAmt)} (${basePct}% du portefeuille).`, { color: SLATE })],
      { x: rx, y: 2.12, w: rw, h: 0.45, fontSize: 11.5, valign: "top" });
    const hyp = [["Prudente", 4], ["Centrale", 5], ["Haute", 6]];
    hyp.forEach(([lab, y0], i) => {
      const y = 2.65 + i * 0.85, central = i === 1, flux = (baseAmt * y0) / 100;
      card(s, rx, y, rw, 0.72, central ? TINT : LIGHT, "hyp" + i);
      txt(s, [T(lab, { bold: true, color: central ? ORANGE : NAVY, breakLine: true }), T(`rendement ${y0}%`, { color: SLATE, fontSize: 11 })],
        { x: rx + 0.2, y, w: 1.4, h: 0.72, fontSize: 12.5, valign: "middle" });
      txt(s, [T("USD " + fmt(flux), { bold: true, fontSize: 20, color: NAVY }), T("  par an", { fontSize: 11, color: SLATE })],
        { x: rx + 1.6, y, w: 2.4, h: 0.72, valign: "middle" });
      txt(s, [T(`≈ USD ${fmt(flux / 4)} / trimestre`, { breakLine: true }), T(`${pctTxt((flux / TOTAL) * 100, 1)} du portefeuille total`)],
        { x: rx + 3.95, y, w: rw - 4.1, h: 0.72, fontSize: 10.5, color: SLATE, align: "right", valign: "middle" });
    });
    txt(s, "Rendements moyens hypothétiques, à titre d'illustration et non garantis. Actions, alternatifs et métaux ne sont pas inclus : leur revenu est faible ou nul.",
      { x: rx, y: 5.2, w: rw, h: 0.42, fontSize: 10, italic: true, color: GREY, valign: "top" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: 5.7, w: rw, h: 1.15, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    txt(s, [
      T("Pour un chiffre précis : ", { bold: true, color: GOLD }),
      T("nous calculerons coupons et flux à partir des rendements et distributions publiés par chaque fonds, et pouvons privilégier des classes de parts de distribution. Si un calendrier de coupons fixe est essentiel, une poche d'obligations en direct peut être envisagée.", { color: WHITE }),
    ], { x: rx + 0.25, y: 5.7, w: rw - 0.5, h: 1.15, fontSize: 11, valign: "middle" });
  }

  // =========================== 10. ACTIONS ===========================
  {
    const s = base("Actions : 25%, la croissance sans la concentration", "Un cœur pondéré par la capitalisation, un complément équipondéré et une poche mondiale", "Le portefeuille");
    const E = [
      [fa.FaLandmark, "iShares Core S&P 500 ETF", 13, "Exposition cœur aux grandes capitalisations américaines, où la dynamique des bénéfices reste la plus forte."],
      [fa.FaBalanceScale, "Xtrackers S&P 500 Equal Weight", 7, "Chaque entreprise du S&P 500 au même poids, pour moins dépendre de quelques méga-caps."],
      [fa.FaGlobeEurope, "Syz Core Equities Certificate", 5, "Exposition aux actions mondiales via un certificat Syz, pour élargir la poche au-delà des États-Unis."],
    ];
    const cw = (CW - 2 * 0.3) / 3;
    for (let i = 0; i < E.length; i++) {
      const [ic, n, p, d] = E[i];
      const x = MX + i * (cw + 0.3), y = 1.75;
      card(s, x, y, cw, 2.15, LIGHT, "eq" + i);
      await iconCircle(s, ic, x + 0.25, y + 0.25, 0.6, ORANGE);
      txt(s, p + "%", { x: x + cw - 1.55, y: y + 0.2, w: 1.3, h: 0.65, fontSize: 30, bold: true, color: ORANGE, align: "right" });
      txt(s, n, { x: x + 0.25, y: y + 1.0, w: cw - 0.5, h: 0.36, fontSize: 14, bold: true, color: NAVY });
      txt(s, d, { x: x + 0.25, y: y + 1.38, w: cw - 0.5, h: 0.7, fontSize: 11.5, color: SLATE, valign: "top" });
    }
    s.addChart(pres.charts.BAR, [
      { name: "Magnificent 7", labels: ["T3 2026", "T4 2026e"], values: [226, 226] },
      { name: "Les 493 autres", labels: ["T3 2026", "T4 2026e"], values: [326, 308] },
    ], {
      x: MX, y: 4.15, w: 5.6, h: 2.4, barDir: "col", chartColors: [NAVY, ORANGE], barGapWidthPct: 60,
      showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0","0"%"', dataLabelColor: NAVY, dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelFontFace: FONT,
      catAxisLabelColor: NAVY, catAxisLabelFontSize: 11, catAxisLabelFontFace: FONT, valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 400,
      valGridLine: { style: "none" }, catGridLine: { style: "none" },
      showLegend: true, legendPos: "r", legendFontSize: 11, legendColor: NAVY, legendFontFace: FONT,
      showTitle: true, title: "Croissance des bénéfices du S&P 500, sur un an", titleFontSize: 12, titleColor: SLATE, titleFontFace: FONT,
    });
    const rx = 6.6, rw = W - MX - rx;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: rx, y: 4.25, w: rw, h: 2.2, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    txt(s, [
      T("Pourquoi une poche équipondérée ?", { bold: true, color: GOLD, fontSize: 14, breakLine: true }),
      T("Au T3 2026, les 493 autres sociétés du S&P 500 ont fait croître leurs bénéfices plus vite que les Magnificent 7, une première depuis le T4 2022. ", { color: WHITE }),
      T("La croissance s'élargit au-delà de l'IA, tandis que les plus grandes valeurs portent le plus de risque lié aux lourds investissements dans l'IA.", { color: WHITE }),
    ], { x: rx + 0.3, y: 4.25, w: rw - 0.6, h: 2.2, fontSize: 12, valign: "middle", paraSpaceAfter: 6 });
  }

  // =========================== 11. DIVERSIFIANTS ===========================
  {
    const s = base("Diversification et liquidités : 14%", "Des positions conçues pour se comporter différemment des actions et des obligations", "Le portefeuille");
    const D = [
      [fa.FaShieldAlt, MINT, "Investissements alternatifs", 9, "Syz Capital Uncorrelated USD", "LU0303831415",
        "Une stratégie hedge fund qui vise des rendements peu corrélés aux marchés actions et obligataires.",
        "Notre house view conserve les hedge funds comme diversifiant central."],
      [fa.FaCoins, MAUVE, "Matières premières", 2, "WisdomTree Metals ETF", "JE00B588CD74",
        "Exposition aux métaux, couverture contre l'inflation et la dépréciation monétaire.",
        "L'or reste surpondéré ; les matières premières au sens large sont passées à neutre."],
      [fa.FaPiggyBank, "D99A00", "Liquidités & monétaire", 3, "Syz AM Money Market USD", "CH0345888363",
        "Liquidité quotidienne rémunérée aux taux courts en USD.",
        "Une réserve pour renforcer les actions lors de replis de marché."],
    ];
    const cw = (CW - 2 * 0.3) / 3;
    for (let i = 0; i < D.length; i++) {
      const [ic, col, cls, p, n, isin, role, view] = D[i];
      const x = MX + i * (cw + 0.3), y = 1.75, h = 4.55;
      card(s, x, y, cw, h, LIGHT, "div" + i);
      await iconCircle(s, ic, x + 0.3, y + 0.3, 0.75, col);
      txt(s, p + "%", { x: x + cw - 1.8, y: y + 0.25, w: 1.5, h: 0.85, fontSize: 40, bold: true, color: col, align: "right" });
      txt(s, cls.toUpperCase(), { x: x + 0.3, y: y + 1.3, w: cw - 0.6, h: 0.3, fontSize: 11, bold: true, color: col, charSpacing: 1 });
      txt(s, n, { x: x + 0.3, y: y + 1.62, w: cw - 0.6, h: 0.4, fontSize: 15, bold: true, color: NAVY });
      txt(s, isin + "  ·  " + usd(p), { x: x + 0.3, y: y + 2.02, w: cw - 0.6, h: 0.3, fontSize: 11, color: GREY });
      txt(s, [T("Rôle", { bold: true, color: NAVY, breakLine: true }), T(role, { color: SLATE })], { x: x + 0.3, y: y + 2.5, w: cw - 0.6, h: 1.0, fontSize: 12, valign: "top" });
      txt(s, [T("Lien avec notre vision", { bold: true, color: NAVY, breakLine: true }), T(view, { color: SLATE })], { x: x + 0.3, y: y + 3.55, w: cw - 0.6, h: 1.0, fontSize: 12, valign: "top" });
    }
  }

  // =========================== 12. RISQUES ===========================
  pres.addSection({ title: "Risques" });
  {
    const s = base("Les risques que nous surveillons, et la réponse du portefeuille", "Nos trois principaux risques pour 2027", "Risques");
    const R = [
      [fa.FaUniversity, "Banques centrales et cycle d'investissement IA", "Hausses de taux et 10 ans américain au-dessus de 5% renchérissent le financement d'un besoin estimé à USD 595 mrd pour les hyperscalers en 2027–28.",
        "Duration obligataire plafonnée à 5 ans ; la poche équipondérée réduit la dépendance aux méga-caps de l'IA."],
      [fa.FaOilCan, "Chocs géopolitiques et énergétiques", "Le conflit au Moyen-Orient pourrait maintenir des prix de l'énergie élevés et relancer l'inflation (piège stagflationniste : 10% de probabilité).",
        "Métaux, alternatifs décorrélés et crédit court ; 3% de liquidités pour saisir les opportunités."],
      [fa.FaFileInvoiceDollar, "Soutenabilité de la dette", "Relance budgétaire et nouvelle dette de guerre pèsent sur les finances publiques américaines ; certains États européens, la France en tête, sont sous pression.",
        "Pas d'emprunts d'État longs ; le cœur est investi en bons du Trésor américain 3–7 ans."],
    ];
    const lx = MX, lw = 6.1, ax = lx + lw + 0.1, rx = ax + 0.55, rw = W - MX - rx;
    txt(s, "RISQUE", { x: lx, y: 1.65, w: 2, h: 0.3, fontSize: 11, bold: true, color: ORANGE, charSpacing: 2 });
    txt(s, "RÉPONSE DU PORTEFEUILLE", { x: rx, y: 1.65, w: 4.5, h: 0.3, fontSize: 11, bold: true, color: NAVY, charSpacing: 2 });
    for (let i = 0; i < R.length; i++) {
      const [ic, t, d, resp] = R[i];
      const y = 2.05 + i * 1.5, h = 1.3;
      card(s, lx, y, lw, h, TINT, "risk" + i);
      await iconCircle(s, ic, lx + 0.25, y + 0.3, 0.6, ORANGE);
      txt(s, t, { x: lx + 1.05, y: y + 0.08, w: lw - 1.25, h: 0.36, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
      txt(s, d, { x: lx + 1.05, y: y + 0.45, w: lw - 1.25, h: 0.8, fontSize: 11, color: SLATE, valign: "top" });
      s.addImage({ data: await icon(fa.FaArrowRight, ORANGE), x: ax + 0.1, y: y + h / 2 - 0.17, w: 0.34, h: 0.34 });
      card(s, rx, y, rw, h, LIGHT, "resp" + i);
      txt(s, resp, { x: rx + 0.3, y, w: rw - 0.6, h, fontSize: 12.5, color: NAVY, valign: "middle" });
    }
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
