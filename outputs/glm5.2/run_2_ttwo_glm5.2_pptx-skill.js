const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3 x 7.5
pres.author = "Take-Two Interactive Financial Overview";
pres.title = "Take-Two Interactive — Financial Overview (FY2021 & H1 FY2022)";

// ---------- Palette ----------
const C = {
  bgDark: "0D1B2A",
  bgDeep: "102A43",
  bgLight: "F4F6FA",
  primary: "1B4965",
  accent: "E63946",
  accent2: "14B8A6",
  textDark: "1B263B",
  textLight: "F4F6FA",
  muted: "64748B",
  cardBg: "FFFFFF",
  cardBorder: "E2E8F0",
  divider: "C9D6E0",
  gold: "F9A03F",
};

const HEADER_FONT = "Georgia";
const BODY_FONT = "Calibri";

const W = 13.3, H = 7.5;

// ---------- Helpers ----------
function addPageFrame(slide, dark = false) {
  slide.background = { color: dark ? C.bgDark : C.bgLight };
}

function addTitleBar(slide, title, opts = {}) {
  const dark = opts.dark;
  const y = opts.y || 0.5;
  slide.addText(title, {
    x: 0.6, y, w: 12.1, h: 0.95,
    fontFace: HEADER_FONT, fontSize: 26, bold: true,
    color: dark ? C.textLight : C.textDark,
    align: "left", valign: "top", margin: 0,
  });
  // small accent square motif (no underline per guidelines)
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.6, y: y + 1.0, w: 0.18, h: 0.18,
    fill: { color: C.accent }, line: { type: "none" },
  });
}

function addSubtitle(slide, text, y = 1.7) {
  slide.addText(text, {
    x: 0.6, y, w: 12.1, h: 0.4,
    fontFace: BODY_FONT, fontSize: 14, italic: true,
    color: C.muted, align: "left", valign: "top", margin: 0,
  });
}

function addSource(slide, text, y = 7.02) {
  slide.addText(text, {
    x: 0.6, y, w: 12.1, h: 0.4,
    fontFace: BODY_FONT, fontSize: 9.5,
    color: C.muted, align: "left", valign: "top", margin: 0,
  });
}

function statCard(slide, x, y, w, h, value, label, accentColor, dark) {
  const bg = dark ? C.bgDeep : C.cardBg;
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: bg },
    line: { color: dark ? "2A4A6B" : C.cardBorder, width: 0.75 },
    shadow: { type: "outer", color: "000000", blur: 8, offset: 2, angle: 90, opacity: 0.10 },
  });
  // left accent bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 0.09, h,
    fill: { color: accentColor }, line: { type: "none" },
  });
  slide.addText(value, {
    x: x + 0.25, y: y + 0.22, w: w - 0.35, h: 0.7,
    fontFace: HEADER_FONT, fontSize: 30, bold: true,
    color: dark ? C.textLight : C.textDark, align: "left", valign: "middle", margin: 0,
  });
  slide.addText(label, {
    x: x + 0.27, y: y + h - 0.55, w: w - 0.4, h: 0.45,
    fontFace: BODY_FONT, fontSize: 12,
    color: dark ? "AEC4D6" : C.muted, align: "left", valign: "middle", margin: 0,
  });
}

function bulletBlock(slide, bullets, x, y, w, h, dark) {
  const runs = bullets.map((b, i) => ({
    text: b,
    options: { bullet: { code: "2022", indent: 14 }, breakLine: i < bullets.length - 1 },
  }));
  slide.addText(runs, {
    x, y, w, h,
    fontFace: BODY_FONT, fontSize: 13.5,
    color: dark ? C.textLight : C.textDark,
    align: "left", valign: "top", margin: 0,
    paraSpaceAfter: 8, lineSpacingMultiple: 1.05,
  });
}

function sectionTag(slide, text, dark) {
  slide.addText(text.toUpperCase(), {
    x: 0.6, y: 0.5, w: 6, h: 0.35,
    fontFace: BODY_FONT, fontSize: 11, bold: true, charSpacing: 3,
    color: C.accent, align: "left", valign: "middle", margin: 0,
  });
}

// ============================================================
// SLIDE 1 — COVER
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s, true);

  // Decorative diagonal block
  s.addShape(pres.shapes.RECTANGLE, {
    x: -1, y: -1, w: 5.5, h: 9.5, fill: { color: C.bgDeep }, line: { type: "none" },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.18, h: H, fill: { color: C.accent }, line: { type: "none" },
  });

  s.addText("TAKE-TWO INTERACTIVE", {
    x: 1.0, y: 1.2, w: 11, h: 0.5,
    fontFace: BODY_FONT, fontSize: 14, bold: true, charSpacing: 6,
    color: C.accent2, align: "left", valign: "middle", margin: 0,
  });

  s.addText("The Financial Story of\nTake-Two Interactive", {
    x: 1.0, y: 2.0, w: 11, h: 2.0,
    fontFace: HEADER_FONT, fontSize: 44, bold: true,
    color: C.textLight, align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.0,
  });

  s.addText(
    "Record fiscal 2021 results and the first half of fiscal 2022 — a publisher of owned, iconic franchises (Nasdaq: TTWO)",
    {
      x: 1.0, y: 4.35, w: 11, h: 1.0,
      fontFace: BODY_FONT, fontSize: 17,
      color: "C9D6E0", align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.15,
    }
  );

  s.addShape(pres.shapes.LINE, {
    x: 1.0, y: 5.7, w: 3.2, h: 0, line: { color: C.accent, width: 2 },
  });

  s.addText("Fiscal year ended March 31, 2021, and the six months ended September 30, 2021", {
    x: 1.0, y: 5.9, w: 11, h: 0.5,
    fontFace: BODY_FONT, fontSize: 13, italic: true,
    color: "AEC4D6", align: "left", valign: "top", margin: 0,
  });

  s.addText("Financial Overview  ·  FY2021 & H1 FY2022", {
    x: 1.0, y: 6.9, w: 11, h: 0.4,
    fontFace: BODY_FONT, fontSize: 11, charSpacing: 2,
    color: C.muted, align: "left", valign: "middle", margin: 0,
  });
}

// ============================================================
// SLIDE 2 — CONTEXT
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Context for this overview");
  addSubtitle(s, "Three lenses on Take-Two: the multi-year trend, the record FY2021, and the early-FY2022 trajectory.");

  const colY = 2.0, colH = 4.6;
  // Left card
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.6, y: colY, w: 6.0, h: colH,
    fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 },
    shadow: { type: "outer", color: "000000", blur: 8, offset: 2, angle: 90, opacity: 0.08 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.6, y: colY, w: 6.0, h: 0.55,
    fill: { color: C.primary }, line: { type: "none" },
  });
  s.addText("What this covers", {
    x: 0.85, y: colY, w: 5.5, h: 0.55,
    fontFace: HEADER_FONT, fontSize: 16, bold: true,
    color: C.textLight, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "This overview summarizes Take-Two's financial performance across revenue, profitability, revenue mix, and capital position.",
    "It draws on three lenses: the multi-year growth trend, the FY2021 record year in detail, and the early-FY2022 trajectory.",
    "All figures are as reported in SEC filings; net bookings is the company's key operational (non-GAAP) metric and is shown alongside GAAP net revenue.",
  ], 0.85, colY + 0.8, 5.5, 3.6, false);

  // Right card
  const rx = 6.9;
  s.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: colY, w: 6.0, h: colH,
    fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 },
    shadow: { type: "outer", color: "000000", blur: 8, offset: 2, angle: 90, opacity: 0.08 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: colY, w: 6.0, h: 0.55,
    fill: { color: C.accent }, line: { type: "none" },
  });
  s.addText("How Take-Two is built", {
    x: rx + 0.25, y: colY, w: 5.5, h: 0.55,
    fontFace: HEADER_FONT, fontSize: 16, bold: true,
    color: C.textLight, align: "left", valign: "middle", margin: 0,
  });

  const rightRuns = [
    { text: "Five publishing labels: ", options: { bold: true, bullet: { code: "2022", indent: 14 }, breakLine: true } },
    { text: "Rockstar Games, 2K, Private Division, Social Point, and Playdots.", options: { indentLevel: 1, breakLine: true } },
    { text: "27 proprietary franchises", options: { bold: true, bullet: { code: "2022", indent: 14 }, breakLine: true } },
    { text: "internally owned across action, sports, strategy, and mobile genres.", options: { indentLevel: 1, breakLine: true } },
    { text: "Grand Theft Auto is the cornerstone IP", options: { bold: true, bullet: { code: "2022", indent: 14 }, breakLine: true } },
    { text: "GTA V alone has sold in over 155 million units since launch.", options: { indentLevel: 1, breakLine: true } },
    { text: "6,495 full-time employees", options: { bold: true, bullet: { code: "2022", indent: 14 }, breakLine: true } },
    { text: "as of March 31, 2021, with 77% in product development.", options: { indentLevel: 1 } },
  ];
  s.addText(rightRuns, {
    x: rx + 0.25, y: colY + 0.8, w: 5.5, h: 3.6,
    fontFace: BODY_FONT, fontSize: 12.5,
    color: C.textDark, align: "left", valign: "top", margin: 0,
    paraSpaceAfter: 6, lineSpacingMultiple: 1.05,
  });

  addSource(s, "Source: Take-Two FY2021 Form 10-K; Q2 FY2022 earnings release & Form 10-Q.");
}

// ============================================================
// SLIDE 3 — KPIs FY2021
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Fiscal 2021 set company records across every headline metric");
  addSubtitle(s, "Four hero metrics — GAAP net revenue, net income, diluted EPS, and non-GAAP net bookings.");

  const cards = [
    { v: "$3,373M", l: "Net Revenue", c: C.primary },
    { v: "$589M", l: "Net Income", c: C.accent },
    { v: "$5.09", l: "Diluted EPS", c: C.accent2 },
    { v: "$3,553M", l: "Net Bookings", c: C.gold },
  ];
  const cy = 2.2, ch = 1.7;
  const cw = 2.8, gap = 0.3, startX = 0.6;
  cards.forEach((card, i) => {
    statCard(s, startX + i * (cw + gap), cy, cw, ch, card.v, card.l, card.c, false);
  });

  // Supporting bullets panel
  const by = 4.25;
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.6, y: by, w: 12.1, h: 2.4,
    fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.6, y: by, w: 0.09, h: 2.4, fill: { color: C.accent2 }, line: { type: "none" },
  });
  s.addText("Supporting context", {
    x: 0.95, y: by + 0.2, w: 11, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Net revenue rose 9% year over year to a company record $3.37 billion.",
    "Net income grew 46% to $589 million, the highest in company history.",
    "Net bookings — the forward-looking demand metric — reached $3.55 billion, up 19%.",
  ], 0.95, by + 0.7, 11.4, 1.6, false);

  addSource(s, "Source: FY2021 10-K, Consolidated Statements of Operations; FY2021 earnings release (Net Bookings).");
}

// ============================================================
// SLIDE 4 — REVENUE TREND (line)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Net revenue has grown every year, up 26% over three years to a record $3.4B");
  addSubtitle(s, "Net revenue, fiscal years ended March 31 ($M)");

  s.addChart(pres.charts.LINE, [{
    name: "Net revenue ($M)",
    labels: ["FY2017", "FY2018", "FY2019", "FY2020", "FY2021"],
    values: [1780, 1793, 2668, 3089, 3373],
  }], {
    x: 0.6, y: 2.0, w: 7.6, h: 4.6,
    chartColors: [C.accent],
    chartArea: { fill: { color: C.cardBg }, roundedCorners: false },
    lineSize: 3, lineSmooth: false,
    showTitle: false,
    showLegend: false,
    catAxisLabelColor: C.muted, catAxisLabelFontSize: 11, catAxisLabelFontFace: BODY_FONT,
    valAxisLabelColor: C.muted, valAxisLabelFontSize: 11, valAxisLabelFontFace: BODY_FONT,
    valGridLine: { color: "E2E8F0", size: 0.5, style: "dash" },
    catGridLine: { style: "none" },
    valAxisMinVal: 0,
    showValue: true, dataLabelColor: C.textDark, dataLabelFontSize: 10, dataLabelFontFace: BODY_FONT, dataLabelPosition: "t",
    dataLabelFormatCode: "$#,##0",
  });

  // Right column panel
  const rx = 8.5, ry = 2.0;
  s.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ry, w: 4.2, h: 4.6,
    fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 },
  });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 0.09, h: 4.6, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("So what", {
    x: rx + 0.3, y: ry + 0.2, w: 3.7, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Five straight years of top-line expansion, accelerating sharply from FY2019 onward.",
    "FY2021's $3.37B is an all-time high, +9% over FY2020 and +26% over FY2019.",
    "Growth has been driven by the shift to recurrent consumer spending (see next section).",
  ], rx + 0.3, ry + 0.75, 3.7, 3.6, false);

  addSource(s, "Source: FY2021 10-K (FY2019–FY2021 exact); stockanalysis.com (FY2017–FY2018). Note: net revenue is GAAP; differs from net bookings.");
}

// ============================================================
// SLIDE 5 — PROFITABILITY (column)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Margins expanded sharply: gross margin reached 54.5% and operating margin 18.7%");
  addSubtitle(s, "Gross margin and operating margin, FY2019–FY2021 (% of net revenue)");

  s.addChart(pres.charts.BAR, [
    { name: "Gross margin", labels: ["FY2019", "FY2020", "FY2021"], values: [42.9, 50.1, 54.5] },
    { name: "Operating margin", labels: ["FY2019", "FY2020", "FY2021"], values: [7.7, 13.8, 18.7] },
  ], {
    x: 0.6, y: 2.0, w: 7.6, h: 4.6,
    barDir: "col",
    chartColors: [C.primary, C.accent],
    chartArea: { fill: { color: C.cardBg } },
    showTitle: false,
    showLegend: true, legendPos: "t", legendColor: C.textDark, legendFontSize: 11, legendFontFace: BODY_FONT,
    catAxisLabelColor: C.muted, catAxisLabelFontSize: 11, catAxisLabelFontFace: BODY_FONT,
    valAxisLabelColor: C.muted, valAxisLabelFontSize: 11, valAxisLabelFontFace: BODY_FONT,
    valGridLine: { color: "E2E8F0", size: 0.5, style: "dash" },
    catGridLine: { style: "none" },
    valAxisMinVal: 0, valAxisMaxVal: 60,
    showValue: true, dataLabelColor: C.textDark, dataLabelFontSize: 10, dataLabelFontFace: BODY_FONT,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0\"%\"",
  });

  const rx = 8.5, ry = 2.0;
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 4.2, h: 4.6, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 0.09, h: 4.6, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("So what", {
    x: rx + 0.3, y: ry + 0.2, w: 3.7, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Gross margin climbed nearly 12 points in two years as higher-margin digital and recurrent revenue grew.",
    "Income from operations more than tripled, from $207M (FY2019) to $629M (FY2021).",
    "Net income margin reached 17.5% in FY2021, up from 12.5% in FY2019.",
  ], rx + 0.3, ry + 0.75, 3.7, 3.6, false);

  addSource(s, "Source: FY2021 10-K, Statements of Operations. Margins computed on GAAP net revenue.");
}

// ============================================================
// SLIDE 6 — REVENUE MIX (column)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Recurrent consumer spending became the majority of revenue, flipping the model");
  addSubtitle(s, "Net revenue by type, FY2020 vs FY2021 ($M)");

  s.addChart(pres.charts.BAR, [
    { name: "FY2020", labels: ["Recurrent consumer spending", "Full game and other"], values: [1385, 1704] },
    { name: "FY2021", labels: ["Recurrent consumer spending", "Full game and other"], values: [2075, 1298] },
  ], {
    x: 0.6, y: 2.0, w: 7.6, h: 4.6,
    barDir: "col",
    chartColors: [C.muted, C.accent],
    chartArea: { fill: { color: C.cardBg } },
    showTitle: false,
    showLegend: true, legendPos: "t", legendColor: C.textDark, legendFontSize: 11, legendFontFace: BODY_FONT,
    catAxisLabelColor: C.textDark, catAxisLabelFontSize: 11, catAxisLabelFontFace: BODY_FONT,
    valAxisLabelColor: C.muted, valAxisLabelFontSize: 11, valAxisLabelFontFace: BODY_FONT,
    valGridLine: { color: "E2E8F0", size: 0.5, style: "dash" },
    catGridLine: { style: "none" },
    valAxisMinVal: 0,
    showValue: true, dataLabelColor: C.textDark, dataLabelFontSize: 10, dataLabelFontFace: BODY_FONT,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "$#,##0",
  });

  const rx = 8.5, ry = 2.0;
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 4.2, h: 4.6, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 0.09, h: 4.6, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("So what", {
    x: rx + 0.3, y: ry + 0.2, w: 3.7, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "RCS grew 50% year over year and became the majority of revenue for the first time.",
    "RCS reached 62% of net revenue in FY2021 (and 63% of net bookings), up from 45% a year earlier.",
    "The shift de-risks the model: revenue is increasingly recurring rather than tied to new-title launches.",
  ], rx + 0.3, ry + 0.75, 3.7, 3.6, false);

  addSource(s, "Source: FY2021 10-K, net revenue by type. RCS = recurrent consumer spending (in-game purchases, virtual currency, add-on content).");
}

// ============================================================
// SLIDE 7 — CHANNEL & GEOGRAPHY (tables)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Revenue is overwhelmingly digital and led by the U.S., with 40% from abroad");
  addSubtitle(s, "FY2021 net revenue split by distribution channel and by geography.");

  const tY = 2.05;
  // Left table — channel
  s.addText("By distribution channel", {
    x: 0.6, y: tY, w: 5.8, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  s.addTable(
    [
      [
        { text: "Channel", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "left" } },
        { text: "FY2021 ($M)", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
        { text: "Share", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
      ],
      [
        { text: "Digital online", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "2,919", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "86.6%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.accent, bold: true, align: "right" } },
      ],
      [
        { text: "Physical retail & other", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "453", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "13.4%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.muted, align: "right" } },
      ],
    ],
    { x: 0.6, y: tY + 0.45, w: 5.8, colW: [2.6, 1.7, 1.5], border: { pt: 0.5, color: C.divider }, rowH: 0.45, valign: "middle" }
  );

  // Right table — geography
  const gx = 6.9;
  s.addText("By geography", {
    x: gx, y: tY, w: 5.8, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  s.addTable(
    [
      [
        { text: "Geography", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "left" } },
        { text: "FY2020 ($M)", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
        { text: "FY2021 ($M)", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
        { text: "Growth", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
      ],
      [
        { text: "United States", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "1,776", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "2,016", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "+14%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.accent, bold: true, align: "right" } },
      ],
      [
        { text: "International", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "1,313", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "1,357", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "+3%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.muted, align: "right" } },
      ],
    ],
    { x: gx, y: tY + 0.45, w: 5.8, colW: [1.9, 1.4, 1.4, 1.1], border: { pt: 0.5, color: C.divider }, rowH: 0.45, valign: "middle" }
  );

  // Bullets panel below
  const by = 4.4;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 12.1, h: 2.3, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 0.09, h: 2.3, fill: { color: C.accent2 }, line: { type: "none" } });
  s.addText("Takeaways", {
    x: 0.95, y: by + 0.15, w: 11, h: 0.35,
    fontFace: HEADER_FONT, fontSize: 14, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Digital delivery reached 86.6% of net revenue (87% of net bookings), up from 63% just two years earlier.",
    "The U.S. drove growth at +14%; international held 40% of revenue, with Asia ~7% of net bookings — a stated expansion opportunity.",
  ], 0.95, by + 0.6, 11.4, 1.6, false);

  addSource(s, "Source: FY2021 10-K, net revenue by distribution channel and by geography.");
}

// ============================================================
// SLIDE 8 — PLATFORM (pie)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Console anchors the business while PC and mobile broaden the base");
  addSubtitle(s, "FY2021 net revenue by platform ($M)");

  s.addChart(pres.charts.PIE, [{
    name: "FY2021 revenue by platform",
    labels: ["Console", "PC and other"],
    values: [2517, 856],
  }], {
    x: 0.6, y: 2.0, w: 7.4, h: 4.7,
    chartColors: [C.primary, C.accent],
    chartArea: { fill: { color: C.cardBg } },
    showTitle: false,
    showLegend: true, legendPos: "b", legendColor: C.textDark, legendFontSize: 12, legendFontFace: BODY_FONT,
    showValue: true, showPercent: true,
    dataLabelColor: "FFFFFF", dataLabelFontSize: 12, dataLabelFontFace: BODY_FONT, dataLabelFormatCode: "0%",
    dataLabelPosition: "outEnd",
  });

  const rx = 8.5, ry = 2.0;
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 4.2, h: 4.6, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 0.09, h: 4.6, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("So what", {
    x: rx + 0.3, y: ry + 0.2, w: 3.7, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Console delivered 75% of FY2021 net revenue, led by the GTA and NBA 2K franchises.",
    "PC and other contributed $856M (25%), including a growing mobile and PC-digital base.",
    "Grand Theft Auto products alone represented 29.2% of total net revenue.",
  ], rx + 0.3, ry + 0.75, 3.7, 3.6, false);

  addSource(s, "Source: FY2021 10-K, net revenue by platform.");
}

// ============================================================
// SLIDE 9 — BALANCE SHEET
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "A fortress balance sheet: $2.7B in cash and investments funds the pipeline");
  addSubtitle(s, "Liquidity, cash generation, and equity at fiscal year-end March 31, 2021.");

  const cards = [
    { v: "$1,423M", l: "Cash & Equivalents", c: C.primary },
    { v: "$1,309M", l: "Short-Term Investments", c: C.accent2 },
    { v: "$912M", l: "Operating Cash Flow", c: C.accent },
    { v: "$3,332M", l: "Stockholders' Equity", c: C.gold },
  ];
  const cy = 2.2, ch = 1.7, cw = 2.8, gap = 0.3, startX = 0.6;
  cards.forEach((card, i) => {
    statCard(s, startX + i * (cw + gap), cy, cw, ch, card.v, card.l, card.c, false);
  });

  const by = 4.25;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 12.1, h: 2.4, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 0.09, h: 2.4, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("Capital position", {
    x: 0.95, y: by + 0.2, w: 11, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Take-Two held $2.7 billion in cash and short-term investments at fiscal year-end, against modest liabilities.",
    "Operating cash flow rose 33% to $912 million, funding development of the multi-year slate internally.",
    "Total assets were $6.0 billion with $3.3 billion of stockholders' equity — ample capacity for content investment and M&A.",
  ], 0.95, by + 0.7, 11.4, 1.6, false);

  addSource(s, "Source: FY2021 10-K, Balance Sheet and Statement of Cash Flows.");
}

// ============================================================
// SLIDE 10 — SECTION DIVIDER H1 FY22
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s, true);

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: H, fill: { color: C.accent }, line: { type: "none" } });

  s.addText("PART TWO", {
    x: 1.0, y: 2.2, w: 10, h: 0.5,
    fontFace: BODY_FONT, fontSize: 14, bold: true, charSpacing: 6,
    color: C.accent2, align: "left", valign: "middle", margin: 0,
  });
  s.addText("The first half of fiscal 2022", {
    x: 1.0, y: 2.8, w: 11, h: 1.4,
    fontFace: HEADER_FONT, fontSize: 42, bold: true,
    color: C.textLight, align: "left", valign: "top", margin: 0,
  });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 4.5, w: 3.0, h: 0, line: { color: C.accent, width: 2 } });
  s.addText("Investing through a transition year while recurrent spending deepens", {
    x: 1.0, y: 4.75, w: 11, h: 0.6,
    fontFace: BODY_FONT, fontSize: 17, italic: true,
    color: "AEC4D6", align: "left", valign: "top", margin: 0,
  });
}

// ============================================================
// SLIDE 11 — Q2 FY22 KPIs
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Q2 FY2022 revenue held steady as the company invested for its largest-ever pipeline");
  addSubtitle(s, "Quarter ended September 30, 2021 — four headline metrics.");

  const cards = [
    { v: "$858M", l: "Q2 Net Revenue", c: C.primary },
    { v: "$20M", l: "Q2 Operating Income", c: C.accent },
    { v: "$0.09", l: "Q2 Diluted EPS", c: C.gold },
    { v: "$985M", l: "Q2 Net Bookings", c: C.accent2 },
  ];
  const cy = 2.2, ch = 1.7, cw = 2.8, gap = 0.3, startX = 0.6;
  cards.forEach((card, i) => {
    statCard(s, startX + i * (cw + gap), cy, cw, ch, card.v, card.l, card.c, false);
  });

  const by = 4.25;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 12.1, h: 2.4, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 0.09, h: 2.4, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("Quarterly dynamics", {
    x: 0.95, y: by + 0.2, w: 11, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Net bookings grew 3% to $985M; recurrent consumer spending rose to 69% of net bookings.",
    "Operating income was $20M (down from $115M a year earlier) as Take-Two stepped up investment in development.",
    "Gross margin was 46.8%; the quarter reflects a deliberate build-up ahead of a record forward slate.",
  ], 0.95, by + 0.7, 11.4, 1.6, false);

  addSource(s, "Source: Q2 FY2022 earnings release and Form 10-Q (quarter ended September 30, 2021).");
}

// ============================================================
// SLIDE 12 — Q2 MIX (tables)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "In Q2, digital and recurrent spending deepened across both geography and channel");
  addSubtitle(s, "Q2 FY2022 net revenue split by geography and by distribution channel.");

  const tY = 2.05;
  // Left — geography
  s.addText("By geography (net revenue)", {
    x: 0.6, y: tY, w: 5.8, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  s.addTable(
    [
      [
        { text: "Geography", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "left" } },
        { text: "Q2 FY22 ($M)", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
        { text: "Share", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
      ],
      [
        { text: "United States", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "515", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "60%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.accent, bold: true, align: "right" } },
      ],
      [
        { text: "International", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "343", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "40%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.muted, align: "right" } },
      ],
    ],
    { x: 0.6, y: tY + 0.45, w: 5.8, colW: [2.8, 1.6, 1.4], border: { pt: 0.5, color: C.divider }, rowH: 0.45, valign: "middle" }
  );

  // Right — channel
  const gx = 6.9;
  s.addText("By channel (net revenue)", {
    x: gx, y: tY, w: 5.8, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  s.addTable(
    [
      [
        { text: "Channel", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "left" } },
        { text: "Q2 FY22 ($M)", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
        { text: "Share", options: { fill: { color: C.primary }, color: "FFFFFF", bold: true, fontFace: BODY_FONT, fontSize: 12, align: "right" } },
      ],
      [
        { text: "Digital online", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "779", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "91%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.accent, bold: true, align: "right" } },
      ],
      [
        { text: "Physical & other", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark } },
        { text: "79", options: { fontFace: BODY_FONT, fontSize: 12, color: C.textDark, align: "right" } },
        { text: "9%", options: { fontFace: BODY_FONT, fontSize: 12, color: C.muted, align: "right" } },
      ],
    ],
    { x: gx, y: tY + 0.45, w: 5.8, colW: [2.8, 1.6, 1.4], border: { pt: 0.5, color: C.divider }, rowH: 0.45, valign: "middle" }
  );

  const by = 4.4;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 12.1, h: 2.3, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: by, w: 0.09, h: 2.3, fill: { color: C.accent2 }, line: { type: "none" } });
  s.addText("Takeaways", {
    x: 0.95, y: by + 0.15, w: 11, h: 0.35,
    fontFace: HEADER_FONT, fontSize: 14, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Digital reached 91% of quarterly net revenue (89% of net bookings) — the structural shift continues.",
    "The U.S./international split held near 60/40, consistent with the full-year FY2021 mix.",
  ], 0.95, by + 0.6, 11.4, 1.6, false);

  addSource(s, "Source: Q2 FY2022 earnings release (quarter ended September 30, 2021).");
}

// ============================================================
// SLIDE 13 — MOBILE (column)
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s);
  addTitleBar(s, "Mobile net revenue nearly doubled, led by Social Point's live-service titles");
  addSubtitle(s, "Mobile net revenue, Q2 FY2021 vs Q2 FY2022 ($M)");

  s.addChart(pres.charts.BAR, [{
    name: "Mobile net revenue ($M)",
    labels: ["Q2 FY2021", "Q2 FY2022"],
    values: [61, 115],
  }], {
    x: 0.6, y: 2.0, w: 7.6, h: 4.6,
    barDir: "col",
    chartColors: [C.accent2],
    chartArea: { fill: { color: C.cardBg } },
    showTitle: false,
    showLegend: false,
    catAxisLabelColor: C.textDark, catAxisLabelFontSize: 12, catAxisLabelFontFace: BODY_FONT,
    valAxisLabelColor: C.muted, valAxisLabelFontSize: 11, valAxisLabelFontFace: BODY_FONT,
    valGridLine: { color: "E2E8F0", size: 0.5, style: "dash" },
    catGridLine: { style: "none" },
    valAxisMinVal: 0,
    showValue: true, dataLabelColor: C.textDark, dataLabelFontSize: 12, dataLabelFontFace: BODY_FONT,
    dataLabelPosition: "outEnd", dataLabelFormatCode: "$#,##0",
  });

  const rx = 8.5, ry = 2.0;
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 4.2, h: 4.6, fill: { color: C.cardBg }, line: { color: C.cardBorder, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: ry, w: 0.09, h: 4.6, fill: { color: C.accent }, line: { type: "none" } });
  s.addText("So what", {
    x: rx + 0.3, y: ry + 0.2, w: 3.7, h: 0.4,
    fontFace: HEADER_FONT, fontSize: 15, bold: true, color: C.primary, align: "left", valign: "middle", margin: 0,
  });
  bulletBlock(s, [
    "Mobile net revenue grew 89% year over year, the fastest-growing platform in the quarter.",
    "Growth was led by Social Point's live-service mobile portfolio and continued in-game spending.",
    "Mobile deepens the recurrent-revenue mix and broadens reach beyond console and PC.",
  ], rx + 0.3, ry + 0.75, 3.7, 3.6, false);

  addSource(s, "Source: Q2 FY2022 Form 10-Q. Mobile is reported within \"PC and other.\"");
}

// ============================================================
// SLIDE 14 — QUOTE
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s, true);

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: H, fill: { color: C.accent }, line: { type: "none" } });

  // Big quotation mark
  s.addText("\u201C", {
    x: 1.0, y: 1.1, w: 2.5, h: 2.0,
    fontFace: HEADER_FONT, fontSize: 120, bold: true,
    color: C.accent, align: "left", valign: "top", margin: 0,
  });

  s.addText("We are entering our strongest development pipeline ever.", {
    x: 1.5, y: 2.7, w: 11.0, h: 2.2,
    fontFace: HEADER_FONT, fontSize: 36, italic: true,
    color: C.textLight, align: "left", valign: "middle", margin: 0, lineSpacingMultiple: 1.1,
  });

  s.addShape(pres.shapes.LINE, { x: 1.5, y: 5.1, w: 2.5, h: 0, line: { color: C.accent2, width: 2 } });
  s.addText("— Strauss Zelnick, Chairman & CEO, on Take-Two's multi-year slate", {
    x: 1.5, y: 5.3, w: 11, h: 0.5,
    fontFace: BODY_FONT, fontSize: 16,
    color: "AEC4D6", align: "left", valign: "middle", margin: 0,
  });
}

// ============================================================
// SLIDE 15 — CLOSING
// ============================================================
{
  const s = pres.addSlide();
  addPageFrame(s, true);

  s.addShape(pres.shapes.RECTANGLE, { x: -1, y: -1, w: 5.5, h: 9.5, fill: { color: C.bgDeep }, line: { type: "none" } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: H, fill: { color: C.accent }, line: { type: "none" } });

  s.addText("CLOSING", {
    x: 1.0, y: 1.0, w: 10, h: 0.45,
    fontFace: BODY_FONT, fontSize: 13, bold: true, charSpacing: 6,
    color: C.accent2, align: "left", valign: "middle", margin: 0,
  });
  s.addText("A record year and a deliberate investment phase", {
    x: 1.0, y: 1.5, w: 11.5, h: 1.4,
    fontFace: HEADER_FONT, fontSize: 36, bold: true,
    color: C.textLight, align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.05,
  });

  // Three takeaway cards (dark)
  const cards = [
    {
      t: "Record FY2021",
      b: "FY2021 delivered record revenue ($3.37B), net income ($589M), and margins, on a model now majority-recurrent.",
      c: C.accent,
    },
    {
      t: "Fortress balance sheet",
      b: "The balance sheet — $2.7B in cash and investments, $912M operating cash flow — funds growth internally.",
      c: C.accent2,
    },
    {
      t: "Investing for the pipeline",
      b: "H1 FY2022 reflects deliberate investment ahead of the strongest pipeline in company history.",
      c: C.gold,
    },
  ];
  const cy = 3.4, ch = 2.0, cw = 3.85, gap = 0.25, startX = 1.0;
  cards.forEach((card, i) => {
    const cx = startX + i * (cw + gap);
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: cy, w: cw, h: ch,
      fill: { color: C.bgDeep }, line: { color: "2A4A6B", width: 0.75 },
      shadow: { type: "outer", color: "000000", blur: 10, offset: 3, angle: 90, opacity: 0.25 },
    });
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cw, h: 0.09, fill: { color: card.c }, line: { type: "none" } });
    s.addText(card.t, {
      x: cx + 0.3, y: cy + 0.25, w: cw - 0.6, h: 0.45,
      fontFace: HEADER_FONT, fontSize: 17, bold: true, color: C.textLight, align: "left", valign: "middle", margin: 0,
    });
    s.addText(card.b, {
      x: cx + 0.3, y: cy + 0.8, w: cw - 0.6, h: 1.05,
      fontFace: BODY_FONT, fontSize: 12.5, color: "C9D6E0", align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.1,
    });
  });

  s.addShape(pres.shapes.LINE, { x: 1.0, y: 6.4, w: 3.0, h: 0, line: { color: C.accent, width: 2 } });
  s.addText("Take-Two Interactive Software, Inc.  ·  Nasdaq: TTWO", {
    x: 1.0, y: 6.6, w: 11, h: 0.4,
    fontFace: BODY_FONT, fontSize: 13, bold: true, charSpacing: 1,
    color: C.textLight, align: "left", valign: "middle", margin: 0,
  });
  s.addText("Source: FY2021 10-K; Q2 FY2022 earnings release.", {
    x: 1.0, y: 7.0, w: 11, h: 0.35,
    fontFace: BODY_FONT, fontSize: 10,
    color: C.muted, align: "left", valign: "middle", margin: 0,
  });
}

// ---------- Write ----------
pres.writeFile({ fileName: "/Users/jackzheng/pptx_ablations/outputs/ttwo_glm5.2_pptx-skill.pptx" })
  .then(fn => console.log("Wrote: " + fn));