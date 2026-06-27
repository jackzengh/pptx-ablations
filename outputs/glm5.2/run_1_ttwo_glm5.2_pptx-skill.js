const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.author = "Take-Two Investor Overview";
pres.title = "Take-Two Interactive — Financial Overview (FY2021 & H1 FY2022)";

// ---- Palette (dark navy + bold red accent, with gold secondary) ----
const C = {
  DARK: "0F1B2D",
  MID: "1B2A41",
  PANEL: "15233A",
  CARD: "F7F8FA",
  CARD2: "FFFFFF",
  ACCENT: "E63946",
  GOLD: "F9A03F",
  TEAL: "2A9D8F",
  WHITE: "FFFFFF",
  MUTED: "6B7280",
  MUTED_DK: "9AA6B8",
  TEXT: "0F1B2D",
  BORDER: "E5E7EB",
  GRID: "E2E8F0",
};

const FONT_H = "Georgia";
const FONT_B = "Calibri";

const makeShadow = () => ({
  type: "outer",
  blur: 8,
  offset: 2,
  angle: 90,
  color: "000000",
  opacity: 0.1,
});
const makeCardShadow = () => ({
  type: "outer",
  blur: 10,
  offset: 3,
  angle: 90,
  color: "000000",
  opacity: 0.12,
});

// ---- Helpers ----
function titleMotif(slide, x, y, titleText, opts = {}) {
  const w = opts.w || 9.0;
  const color = opts.color || C.TEXT;
  slide.addShape(pres.shapes.RECTANGLE, {
    x,
    y: y + 0.07,
    w: 0.15,
    h: 0.15,
    fill: { color: opts.motifColor || C.ACCENT },
    line: { type: "none" },
  });
  slide.addText(titleText, {
    x: x + 0.3,
    y: y - 0.08,
    w: w - 0.3,
    h: 0.95,
    fontSize: opts.fontSize || 23,
    fontFace: FONT_H,
    bold: true,
    color,
    align: "left",
    valign: "top",
    margin: 0,
  });
}

function chartSubtitle(slide, x, y, text, color) {
  slide.addText(text, {
    x,
    y,
    w: 9.0,
    h: 0.3,
    fontSize: 11,
    fontFace: FONT_B,
    italic: true,
    color: color || C.MUTED,
    align: "left",
    valign: "middle",
    margin: 0,
  });
}

function sourceLine(slide, text, y, color) {
  slide.addText(text, {
    x: 0.5,
    y,
    w: 9.0,
    h: 0.45,
    fontSize: 8.5,
    fontFace: FONT_B,
    italic: true,
    color: color || C.MUTED,
    align: "left",
    valign: "top",
    margin: 0,
  });
}

function statCard(slide, x, y, w, h, label, value, valColor, dark) {
  const fillC = dark ? C.PANEL : C.CARD;
  const txtC = dark ? C.WHITE : C.TEXT;
  const labelC = dark ? C.MUTED_DK : C.MUTED;
  slide.addShape(pres.shapes.RECTANGLE, {
    x,
    y,
    w,
    h,
    fill: { color: fillC },
    line: { color: dark ? C.MID : C.BORDER, width: 0.75 },
    shadow: makeCardShadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x,
    y,
    w: 0.09,
    h,
    fill: { color: valColor || C.ACCENT },
    line: { type: "none" },
  });
  slide.addText(label, {
    x: x + 0.24,
    y: y + 0.16,
    w: w - 0.4,
    h: 0.28,
    fontSize: 9.5,
    fontFace: FONT_B,
    color: labelC,
    bold: true,
    charSpacing: 3,
    align: "left",
    valign: "middle",
    margin: 0,
  });
  slide.addText(value, {
    x: x + 0.24,
    y: y + 0.46,
    w: w - 0.4,
    h: h - 0.6,
    fontSize: 28,
    fontFace: FONT_H,
    bold: true,
    color: txtC,
    align: "left",
    valign: "middle",
    margin: 0,
  });
}

function richBullets(slide, x, y, w, h, items, opts = {}) {
  const runs = [];
  const baseColor = opts.color || C.TEXT;
  const size = opts.size || 11.5;
  items.forEach((item, i) => {
    const parts = Array.isArray(item) ? item : [{ text: item }];
    parts.forEach((p, j) => {
      runs.push({
        text: p.text,
        options: {
          bullet: j === 0,
          breakLine: j === parts.length - 1 && i < items.length - 1,
          bold: !!p.bold,
          color: p.color || baseColor,
          fontSize: p.size || size,
          fontFace: FONT_B,
          paraSpaceAfter:
            j === parts.length - 1
              ? opts.spaceAfter != null
                ? opts.spaceAfter
                : 7
              : 0,
        },
      });
    });
  });
  slide.addText(runs, {
    x,
    y,
    w,
    h,
    align: "left",
    valign: "top",
    margin: 0,
    lineSpacingMultiple: 1.05,
  });
}

function infoCard(slide, x, y, w, h, header, headerColor) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x,
    y,
    w,
    h,
    fill: { color: C.CARD },
    line: { color: C.BORDER, width: 0.75 },
    shadow: makeCardShadow(),
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x,
    y,
    w: 0.09,
    h,
    fill: { color: headerColor || C.ACCENT },
    line: { type: "none" },
  });
  slide.addText(header, {
    x: x + 0.26,
    y: y + 0.18,
    w: w - 0.5,
    h: 0.4,
    fontSize: 14,
    fontFace: FONT_H,
    bold: true,
    color: C.TEXT,
    align: "left",
    valign: "middle",
    margin: 0,
  });
}

function tableStyle(fillHead, txtHead) {
  return {
    colW: undefined,
    border: { type: "solid", pt: 0.5, color: C.BORDER },
    rowH: 0.34,
    fontFace: FONT_B,
    fontSize: 11,
    color: C.TEXT,
    align: "left",
    valign: "middle",
    autoPage: false,
    margin: [0, 6, 0, 6],
  };
}

// ============================================================
// SLIDE 1 — COVER
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.DARK };

  // left thick accent bar (motif)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0,
    y: 0,
    w: 0.28,
    h: 5.625,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  // subtle mid panel block right side
  s.addShape(pres.shapes.RECTANGLE, {
    x: 6.6,
    y: 0,
    w: 3.4,
    h: 5.625,
    fill: { color: C.MID },
    line: { type: "none" },
  });
  // accent square motif
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 1.0,
    w: 0.18,
    h: 0.18,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });

  s.addText("TAKE-TWO INTERACTIVE", {
    x: 1.2,
    y: 0.92,
    w: 6,
    h: 0.4,
    fontSize: 12,
    fontFace: FONT_B,
    bold: true,
    color: C.MUTED_DK,
    charSpacing: 6,
    align: "left",
    valign: "middle",
    margin: 0,
  });

  s.addText("The Financial Story of\nTake-Two Interactive", {
    x: 0.9,
    y: 1.5,
    w: 7.5,
    h: 1.7,
    fontSize: 40,
    fontFace: FONT_H,
    bold: true,
    color: C.WHITE,
    align: "left",
    valign: "top",
    margin: 0,
    lineSpacingMultiple: 1.0,
  });

  s.addText(
    "Record fiscal 2021 results and the first half of fiscal 2022 — a publisher of owned, iconic franchises (Nasdaq: TTWO)",
    {
      x: 0.9,
      y: 3.25,
      w: 7.4,
      h: 1.0,
      fontSize: 14,
      fontFace: FONT_B,
      color: C.MUTED_DK,
      align: "left",
      valign: "top",
      margin: 0,
      lineSpacingMultiple: 1.15,
    },
  );

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 4.35,
    w: 1.6,
    h: 0.03,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  s.addText(
    "Fiscal year ended March 31, 2021, and the six months ended September 30, 2021",
    {
      x: 0.9,
      y: 4.5,
      w: 7.4,
      h: 0.6,
      fontSize: 11,
      fontFace: FONT_B,
      italic: true,
      color: C.MUTED_DK,
      align: "left",
      valign: "top",
      margin: 0,
    },
  );

  // right panel: big ticker
  s.addText("TTWO", {
    x: 6.8,
    y: 2.1,
    w: 3.0,
    h: 1.2,
    fontSize: 64,
    fontFace: FONT_H,
    bold: true,
    color: C.ACCENT,
    align: "center",
    valign: "middle",
    margin: 0,
  });
  s.addText("Nasdaq", {
    x: 6.8,
    y: 3.2,
    w: 3.0,
    h: 0.4,
    fontSize: 12,
    fontFace: FONT_B,
    color: C.MUTED_DK,
    charSpacing: 4,
    align: "center",
    valign: "middle",
    margin: 0,
  });
  s.addText("FY2021 10-K\nQ2 FY2022 10-Q", {
    x: 6.8,
    y: 4.4,
    w: 3.0,
    h: 0.7,
    fontSize: 10,
    fontFace: FONT_B,
    color: C.MUTED_DK,
    align: "center",
    valign: "top",
    margin: 0,
    lineSpacingMultiple: 1.2,
  });
}

// ============================================================
// SLIDE 2 — CONTEXT
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(s, 0.5, 0.42, "Context for this overview");

  const cardY = 1.35,
    cardH = 3.55;
  const leftX = 0.5,
    leftW = 4.45;
  const rightX = 5.15,
    rightW = 4.35;

  infoCard(s, leftX, cardY, leftW, cardH, "What this covers", C.ACCENT);
  richBullets(s, leftX + 0.28, cardY + 0.7, leftW - 0.55, cardH - 0.9, [
    "This overview summarizes Take-Two's financial performance across revenue, profitability, revenue mix, and capital position.",
    "It draws on three lenses: the multi-year growth trend, the FY2021 record year in detail, and the early-FY2022 trajectory.",
    [
      { text: "All figures are as reported in SEC filings; ", bold: false },
      { text: "net bookings", bold: true },
      {
        text: " is the company's key operational (non-GAAP) metric and is shown alongside GAAP net revenue.",
      },
    ],
  ]);

  infoCard(s, rightX, cardY, rightW, cardH, "How Take-Two is built", C.GOLD);
  richBullets(s, rightX + 0.28, cardY + 0.7, rightW - 0.55, cardH - 0.9, [
    [
      [
        { text: "Five publishing labels:", bold: true },
        {
          text: " Rockstar Games, 2K, Private Division, Social Point, and Playdots.",
        },
      ],
    ],
    [
      [
        { text: "27 proprietary franchises", bold: true },
        {
          text: ", internally owned across action, sports, strategy, and mobile genres.",
        },
      ],
    ],
    [
      [
        { text: "Grand Theft Auto", bold: true },
        {
          text: " is the cornerstone IP — GTA V alone has sold in over 155 million units since launch.",
        },
      ],
    ],
    [
      [
        { text: "6,495 full-time employees", bold: true },
        { text: " as of March 31, 2021, with 77% in product development." },
      ],
    ],
  ]);

  sourceLine(
    s,
    "Source: Take-Two FY2021 Form 10-K; Q2 FY2022 earnings release & Form 10-Q.",
    5.15,
  );
}

// ============================================================
// SLIDE 3 — KPIs
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Fiscal 2021 set company records across every headline metric",
  );

  const cy = 1.45,
    ch = 1.7;
  const gap = 0.18;
  const cw = (9.0 - 3 * gap) / 4;
  const stats = [
    { label: "NET REVENUE", value: "$3,373M", color: C.ACCENT },
    { label: "NET INCOME", value: "$589M", color: C.GOLD },
    { label: "DILUTED EPS", value: "$5.09", color: C.TEAL },
    { label: "NET BOOKINGS", value: "$3,553M", color: C.MID },
  ];
  stats.forEach((st, i) => {
    statCard(
      s,
      0.5 + i * (cw + gap),
      cy,
      cw,
      ch,
      st.label,
      st.value,
      st.color,
      false,
    );
  });

  // supporting context card
  const by = 3.45,
    bh = 1.5;
  infoCard(s, 0.5, by, 9.0, bh, "What the records mean", C.ACCENT);
  richBullets(
    s,
    0.78,
    by + 0.62,
    8.5,
    bh - 0.8,
    [
      [
        [
          { text: "Net revenue rose 9% year over year ", bold: false },
          { text: "to a company record $3.37 billion.", bold: true },
        ],
      ],
      [
        [
          { text: "Net income grew 46% to $589 million, ", bold: false },
          { text: "the highest in company history.", bold: true },
        ],
      ],
      [
        [
          { text: "Net bookings", bold: true },
          {
            text: " — the forward-looking demand metric — reached $3.55 billion, up 19%.",
          },
        ],
      ],
    ],
    { spaceAfter: 4 },
  );

  sourceLine(
    s,
    "Source: FY2021 10-K, Consolidated Statements of Operations; FY2021 earnings release (Net Bookings).",
    5.15,
  );
}

// ============================================================
// SLIDE 4 — REVENUE TREND (line chart)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Net revenue has grown every year, up 26% over three years to a record $3.4B",
  );
  chartSubtitle(s, 0.8, 1.18, "Net revenue, fiscal years ended March 31 ($M)");

  s.addChart(
    pres.charts.LINE,
    [
      {
        name: "Net revenue ($M)",
        labels: ["FY2017", "FY2018", "FY2019", "FY2020", "FY2021"],
        values: [1780, 1793, 2668, 3089, 3373],
      },
    ],
    {
      x: 0.5,
      y: 1.5,
      w: 5.7,
      h: 3.35,
      chartColors: [C.ACCENT],
      chartArea: { fill: { color: C.WHITE }, roundedCorners: false },
      plotArea: { fill: { color: C.WHITE } },
      lineSize: 3,
      lineSmooth: false,
      lineDataSymbol: "circle",
      lineDataSymbolSize: 8,
      showValue: true,
      dataLabelColor: C.TEXT,
      dataLabelFontFace: FONT_B,
      dataLabelFontSize: 10,
      dataLabelPosition: "t",
      catAxisLabelColor: C.MUTED,
      catAxisLabelFontSize: 10,
      catAxisLabelFontFace: FONT_B,
      valAxisLabelColor: C.MUTED,
      valAxisLabelFontSize: 9,
      valAxisHidden: false,
      valGridLine: { color: C.GRID, size: 0.5, style: "dash" },
      catGridLine: { style: "none" },
      showLegend: false,
      showTitle: false,
    },
  );

  // right column
  const rx = 6.55,
    rw = 3.0;
  richBullets(s, rx, 1.55, rw, 2.6, [
    "Five straight years of top-line expansion, accelerating sharply from FY2019 onward.",
    [
      [
        { text: "FY2021's $3.37B ", bold: true },
        { text: "is an all-time high, +9% over FY2020 and +26% over FY2019." },
      ],
    ],
    "Growth has been driven by the shift to recurrent consumer spending (see next section).",
  ]);

  sourceLine(
    s,
    "Source: FY2021 10-K (FY2019–FY2021 exact); stockanalysis.com (FY2017–FY2018). Note: net revenue is GAAP; differs from net bookings.",
    5.15,
  );
}

// ============================================================
// SLIDE 5 — PROFITABILITY (column chart)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Margins expanded sharply: gross margin reached 54.5% and operating margin 18.7%",
  );
  chartSubtitle(
    s,
    0.8,
    1.18,
    "Gross margin and operating margin, FY2019–FY2021 (% of net revenue)",
  );

  s.addChart(
    pres.charts.BAR,
    [
      {
        name: "Gross margin",
        labels: ["FY2019", "FY2020", "FY2021"],
        values: [42.9, 50.1, 54.5],
      },
      {
        name: "Operating margin",
        labels: ["FY2019", "FY2020", "FY2021"],
        values: [7.7, 13.8, 18.7],
      },
    ],
    {
      x: 0.5,
      y: 1.5,
      w: 5.7,
      h: 3.35,
      barDir: "col",
      chartColors: [C.ACCENT, C.MID],
      chartArea: { fill: { color: C.WHITE }, roundedCorners: false },
      plotArea: { fill: { color: C.WHITE } },
      barGapWidthPct: 60,
      showValue: true,
      dataLabelColor: C.TEXT,
      dataLabelFontFace: FONT_B,
      dataLabelFontSize: 9,
      dataLabelPosition: "outEnd",
      dataLabelFormatCode: '0.0"%"',
      catAxisLabelColor: C.MUTED,
      catAxisLabelFontSize: 10,
      catAxisLabelFontFace: FONT_B,
      valAxisLabelColor: C.MUTED,
      valAxisLabelFontSize: 9,
      valAxisHidden: false,
      valAxisMaxVal: 60,
      valGridLine: { color: C.GRID, size: 0.5, style: "dash" },
      catGridLine: { style: "none" },
      showLegend: true,
      legendPos: "t",
      legendColor: C.TEXT,
      legendFontSize: 10,
      legendFontFace: FONT_B,
      showTitle: false,
    },
  );

  const rx = 6.55,
    rw = 3.0;
  richBullets(s, rx, 1.55, rw, 2.6, [
    "Gross margin climbed nearly 12 points in two years as higher-margin digital and recurrent revenue grew.",
    [
      [
        { text: "Income from operations more than tripled, ", bold: true },
        { text: "from $207M (FY2019) to $629M (FY2021)." },
      ],
    ],
    [
      [
        { text: "Net income margin reached 17.5% ", bold: true },
        { text: "in FY2021, up from 12.5% in FY2019." },
      ],
    ],
  ]);

  sourceLine(
    s,
    "Source: FY2021 10-K, Statements of Operations. Margins computed on GAAP net revenue.",
    5.15,
  );
}

// ============================================================
// SLIDE 6 — REVENUE MIX (stacked column)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Recurrent consumer spending became the majority of revenue, flipping the model",
  );
  chartSubtitle(s, 0.8, 1.18, "Net revenue by type, FY2020 vs FY2021 ($M)");

  s.addChart(
    pres.charts.BAR,
    [
      {
        name: "Recurrent consumer spending",
        labels: ["FY2020", "FY2021"],
        values: [1385, 2075],
      },
      {
        name: "Full game and other",
        labels: ["FY2020", "FY2021"],
        values: [1704, 1298],
      },
    ],
    {
      x: 0.5,
      y: 1.5,
      w: 5.7,
      h: 3.35,
      barDir: "col",
      barGrouping: "stacked",
      chartColors: [C.ACCENT, C.MID],
      chartArea: { fill: { color: C.WHITE }, roundedCorners: false },
      plotArea: { fill: { color: C.WHITE } },
      barGapWidthPct: 80,
      showValue: true,
      dataLabelColor: C.WHITE,
      dataLabelFontFace: FONT_B,
      dataLabelFontSize: 10,
      dataLabelPosition: "center",
      catAxisLabelColor: C.MUTED,
      catAxisLabelFontSize: 11,
      catAxisLabelFontFace: FONT_B,
      valAxisLabelColor: C.MUTED,
      valAxisLabelFontSize: 9,
      valAxisHidden: false,
      valGridLine: { color: C.GRID, size: 0.5, style: "dash" },
      catGridLine: { style: "none" },
      showLegend: true,
      legendPos: "t",
      legendColor: C.TEXT,
      legendFontSize: 10,
      legendFontFace: FONT_B,
      showTitle: false,
    },
  );

  const rx = 6.55,
    rw = 3.0;
  richBullets(s, rx, 1.55, rw, 2.7, [
    [
      [
        { text: "RCS grew 50% year over year ", bold: true },
        { text: "and became the majority of revenue for the first time." },
      ],
    ],
    [
      [
        { text: "RCS reached 62% of net revenue ", bold: true },
        {
          text: "in FY2021 (and 63% of net bookings), up from 45% a year earlier.",
        },
      ],
    ],
    "The shift de-risks the model: revenue is increasingly recurring rather than tied to new-title launches.",
  ]);

  sourceLine(
    s,
    "Source: FY2021 10-K, net revenue by type. RCS = recurrent consumer spending (in-game purchases, virtual currency, add-on content).",
    5.15,
  );
}

// ============================================================
// SLIDE 7 — CHANNEL & GEOGRAPHY (two tables)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Revenue is overwhelmingly digital and led by the U.S., with 40% from abroad",
  );

  const ty = 1.35;
  // Left table — channel
  s.addText("By distribution channel", {
    x: 0.5,
    y: ty,
    w: 4.3,
    h: 0.3,
    fontSize: 12,
    fontFace: FONT_H,
    bold: true,
    color: C.TEXT,
    align: "left",
    margin: 0,
  });
  s.addTable(
    [
      [
        {
          text: "Channel",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
          },
        },
        {
          text: "FY2021 ($M)",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
        {
          text: "Share",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
      ],
      [
        "Digital online",
        { text: "2,919", options: { align: "right" } },
        {
          text: "86.6%",
          options: { align: "right", color: C.ACCENT, bold: true },
        },
      ],
      [
        "Physical retail & other",
        { text: "453", options: { align: "right" } },
        { text: "13.4%", options: { align: "right" } },
      ],
    ],
    {
      x: 0.5,
      y: ty + 0.35,
      w: 4.3,
      colW: [2.0, 1.3, 1.0],
      border: { type: "solid", pt: 0.5, color: C.BORDER },
      rowH: 0.36,
      fontFace: FONT_B,
      fontSize: 11,
      color: C.TEXT,
      valign: "middle",
      autoPage: false,
      margin: [0, 6, 0, 6],
    },
  );

  // Right table — geography
  const rx = 5.2;
  s.addText("By geography", {
    x: rx,
    y: ty,
    w: 4.3,
    h: 0.3,
    fontSize: 12,
    fontFace: FONT_H,
    bold: true,
    color: C.TEXT,
    align: "left",
    margin: 0,
  });
  s.addTable(
    [
      [
        {
          text: "Geography",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
          },
        },
        {
          text: "FY2020 ($M)",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
        {
          text: "FY2021 ($M)",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
        {
          text: "Growth",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
      ],
      [
        "United States",
        { text: "1,776", options: { align: "right" } },
        { text: "2,016", options: { align: "right" } },
        {
          text: "+14%",
          options: { align: "right", color: C.ACCENT, bold: true },
        },
      ],
      [
        "International",
        { text: "1,313", options: { align: "right" } },
        { text: "1,357", options: { align: "right" } },
        { text: "+3%", options: { align: "right" } },
      ],
    ],
    {
      x: rx,
      y: ty + 0.35,
      w: 4.3,
      colW: [1.5, 1.1, 1.1, 0.6],
      border: { type: "solid", pt: 0.5, color: C.BORDER },
      rowH: 0.36,
      fontFace: FONT_B,
      fontSize: 11,
      color: C.TEXT,
      valign: "middle",
      autoPage: false,
      margin: [0, 6, 0, 6],
    },
  );

  // bullets below
  const by = 3.4;
  infoCard(s, 0.5, by, 9.0, 1.55, "What stands out", C.ACCENT);
  richBullets(
    s,
    0.78,
    by + 0.6,
    8.5,
    0.9,
    [
      [
        [
          {
            text: "Digital delivery reached 86.6% of net revenue ",
            bold: true,
          },
          {
            text: "(87% of net bookings), up from 63% just two years earlier.",
          },
        ],
      ],
      [
        [
          { text: "The U.S. drove growth at +14%; ", bold: true },
          {
            text: "international held 40% of revenue, with Asia ~7% of net bookings — a stated expansion opportunity.",
          },
        ],
      ],
    ],
    { spaceAfter: 3 },
  );

  sourceLine(
    s,
    "Source: FY2021 10-K, net revenue by distribution channel and by geography.",
    5.15,
  );
}

// ============================================================
// SLIDE 8 — PLATFORM (pie chart)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Console anchors the business while PC and mobile broaden the base",
  );
  chartSubtitle(s, 0.8, 1.18, "FY2021 net revenue by platform ($M)");

  s.addChart(
    pres.charts.PIE,
    [
      {
        name: "Platform",
        labels: ["Console ($2,517M)", "PC and other ($856M)"],
        values: [2517, 856],
      },
    ],
    {
      x: 0.5,
      y: 1.5,
      w: 5.5,
      h: 3.35,
      chartColors: [C.ACCENT, C.MID],
      chartArea: { fill: { color: C.WHITE } },
      showPercent: true,
      showLegend: true,
      legendPos: "b",
      legendColor: C.TEXT,
      legendFontSize: 11,
      legendFontFace: FONT_B,
      dataLabelColor: C.WHITE,
      dataLabelFontSize: 12,
      dataLabelFontFace: FONT_B,
      dataLabelFormatCode: "0%",
      showTitle: false,
      holeSize: 0,
    },
  );

  const rx = 6.5,
    rw = 3.05;
  richBullets(s, rx, 1.55, rw, 2.6, [
    [
      [
        { text: "Console delivered 75% of FY2021 net revenue, ", bold: true },
        { text: "led by the GTA and NBA 2K franchises." },
      ],
    ],
    [
      [
        { text: "PC and other contributed $856M (25%), ", bold: true },
        { text: "including a growing mobile and PC-digital base." },
      ],
    ],
    [
      [
        { text: "Grand Theft Auto", bold: true },
        { text: " products alone represented 29.2% of total net revenue." },
      ],
    ],
  ]);

  sourceLine(s, "Source: FY2021 10-K, net revenue by platform.", 5.15);
}

// ============================================================
// SLIDE 9 — BALANCE SHEET (stat cards)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "A fortress balance sheet: $2.7B in cash and investments funds the pipeline",
  );

  const cy = 1.45,
    ch = 1.7;
  const gap = 0.18;
  const cw = (9.0 - 3 * gap) / 4;
  const stats = [
    { label: "CASH & EQUIVALENTS", value: "$1,423M", color: C.ACCENT },
    { label: "SHORT-TERM INVESTMENTS", value: "$1,309M", color: C.GOLD },
    { label: "OPERATING CASH FLOW", value: "$912M", color: C.TEAL },
    { label: "STOCKHOLDERS' EQUITY", value: "$3,332M", color: C.MID },
  ];
  stats.forEach((st, i) => {
    statCard(
      s,
      0.5 + i * (cw + gap),
      cy,
      cw,
      ch,
      st.label,
      st.value,
      st.color,
      false,
    );
  });

  const by = 3.45,
    bh = 1.5;
  infoCard(s, 0.5, by, 9.0, bh, "Capital position", C.ACCENT);
  richBullets(
    s,
    0.78,
    by + 0.62,
    8.5,
    bh - 0.8,
    [
      [
        [
          {
            text: "Take-Two held $2.7 billion in cash and short-term investments ",
            bold: true,
          },
          { text: "at fiscal year-end, against modest liabilities." },
        ],
      ],
      [
        [
          {
            text: "Operating cash flow rose 33% to $912 million, ",
            bold: true,
          },
          { text: "funding development of the multi-year slate internally." },
        ],
      ],
      [
        [
          { text: "Total assets were $6.0 billion ", bold: true },
          {
            text: "with $3.3 billion of stockholders' equity — ample capacity for content investment and M&A.",
          },
        ],
      ],
    ],
    { spaceAfter: 3 },
  );

  sourceLine(
    s,
    "Source: FY2021 10-K, Balance Sheet and Statement of Cash Flows.",
    5.15,
  );
}

// ============================================================
// SLIDE 10 — SECTION DIVIDER (Part Two)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.DARK };
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0,
    y: 0,
    w: 0.28,
    h: 5.625,
    fill: { color: C.GOLD },
    line: { type: "none" },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 1.5,
    w: 0.18,
    h: 0.18,
    fill: { color: C.GOLD },
    line: { type: "none" },
  });
  s.addText("PART TWO", {
    x: 1.2,
    y: 1.42,
    w: 6,
    h: 0.4,
    fontSize: 12,
    fontFace: FONT_B,
    bold: true,
    color: C.MUTED_DK,
    charSpacing: 6,
    align: "left",
    valign: "middle",
    margin: 0,
  });
  s.addText("The first half of\nfiscal 2022", {
    x: 0.9,
    y: 2.0,
    w: 8.2,
    h: 1.7,
    fontSize: 42,
    fontFace: FONT_H,
    bold: true,
    color: C.WHITE,
    align: "left",
    valign: "top",
    margin: 0,
    lineSpacingMultiple: 1.0,
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 3.85,
    w: 1.6,
    h: 0.03,
    fill: { color: C.GOLD },
    line: { type: "none" },
  });
  s.addText(
    "Investing through a transition year while recurrent spending deepens",
    {
      x: 0.9,
      y: 4.0,
      w: 8.0,
      h: 0.7,
      fontSize: 14,
      fontFace: FONT_B,
      italic: true,
      color: C.MUTED_DK,
      align: "left",
      valign: "top",
      margin: 0,
    },
  );
}

// ============================================================
// SLIDE 11 — Q2 FY2022 KPIs
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Q2 FY2022 revenue held steady as the company invested for its largest-ever pipeline",
  );

  const cy = 1.45,
    ch = 1.7;
  const gap = 0.18;
  const cw = (9.0 - 3 * gap) / 4;
  const stats = [
    { label: "Q2 NET REVENUE", value: "$858M", color: C.ACCENT },
    { label: "Q2 OPERATING INCOME", value: "$20M", color: C.GOLD },
    { label: "Q2 DILUTED EPS", value: "$0.09", color: C.TEAL },
    { label: "Q2 NET BOOKINGS", value: "$985M", color: C.MID },
  ];
  stats.forEach((st, i) => {
    statCard(
      s,
      0.5 + i * (cw + gap),
      cy,
      cw,
      ch,
      st.label,
      st.value,
      st.color,
      false,
    );
  });

  const by = 3.45,
    bh = 1.5;
  infoCard(s, 0.5, by, 9.0, bh, "Behind the quarter", C.ACCENT);
  richBullets(
    s,
    0.78,
    by + 0.62,
    8.5,
    bh - 0.8,
    [
      [
        [
          { text: "Net bookings grew 3% to $985M; ", bold: true },
          { text: "recurrent consumer spending rose to 69% of net bookings." },
        ],
      ],
      [
        [
          { text: "Operating income was $20M ", bold: true },
          {
            text: "(down from $115M a year earlier) as Take-Two stepped up investment in development.",
          },
        ],
      ],
      [
        [
          { text: "Gross margin was 46.8%; ", bold: true },
          {
            text: "the quarter reflects a deliberate build-up ahead of a record forward slate.",
          },
        ],
      ],
    ],
    { spaceAfter: 3 },
  );

  sourceLine(
    s,
    "Source: Q2 FY2022 earnings release and Form 10-Q (quarter ended September 30, 2021).",
    5.15,
  );
}

// ============================================================
// SLIDE 12 — Q2 MIX (two tables)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "In Q2, digital and recurrent spending deepened across both geography and channel",
  );

  const ty = 1.35;
  s.addText("By geography (net revenue)", {
    x: 0.5,
    y: ty,
    w: 4.3,
    h: 0.3,
    fontSize: 12,
    fontFace: FONT_H,
    bold: true,
    color: C.TEXT,
    align: "left",
    margin: 0,
  });
  s.addTable(
    [
      [
        {
          text: "Geography",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
          },
        },
        {
          text: "Q2 FY22 ($M)",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
        {
          text: "Share",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
      ],
      [
        "United States",
        { text: "515", options: { align: "right" } },
        {
          text: "60%",
          options: { align: "right", color: C.ACCENT, bold: true },
        },
      ],
      [
        "International",
        { text: "343", options: { align: "right" } },
        { text: "40%", options: { align: "right" } },
      ],
    ],
    {
      x: 0.5,
      y: ty + 0.35,
      w: 4.3,
      colW: [2.0, 1.3, 1.0],
      border: { type: "solid", pt: 0.5, color: C.BORDER },
      rowH: 0.36,
      fontFace: FONT_B,
      fontSize: 11,
      color: C.TEXT,
      valign: "middle",
      autoPage: false,
      margin: [0, 6, 0, 6],
    },
  );

  const rx = 5.2;
  s.addText("By channel (net revenue)", {
    x: rx,
    y: ty,
    w: 4.3,
    h: 0.3,
    fontSize: 12,
    fontFace: FONT_H,
    bold: true,
    color: C.TEXT,
    align: "left",
    margin: 0,
  });
  s.addTable(
    [
      [
        {
          text: "Channel",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
          },
        },
        {
          text: "Q2 FY22 ($M)",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
        {
          text: "Share",
          options: {
            fill: { color: C.MID },
            color: C.WHITE,
            bold: true,
            fontSize: 11,
            align: "right",
          },
        },
      ],
      [
        "Digital online",
        { text: "779", options: { align: "right" } },
        {
          text: "91%",
          options: { align: "right", color: C.ACCENT, bold: true },
        },
      ],
      [
        "Physical & other",
        { text: "79", options: { align: "right" } },
        { text: "9%", options: { align: "right" } },
      ],
    ],
    {
      x: rx,
      y: ty + 0.35,
      w: 4.3,
      colW: [2.0, 1.3, 1.0],
      border: { type: "solid", pt: 0.5, color: C.BORDER },
      rowH: 0.36,
      fontFace: FONT_B,
      fontSize: 11,
      color: C.TEXT,
      valign: "middle",
      autoPage: false,
      margin: [0, 6, 0, 6],
    },
  );

  const by = 3.4;
  infoCard(s, 0.5, by, 9.0, 1.55, "What stands out", C.ACCENT);
  richBullets(
    s,
    0.78,
    by + 0.6,
    8.5,
    0.9,
    [
      [
        [
          { text: "Digital reached 91% of quarterly net revenue ", bold: true },
          { text: "(89% of net bookings) — the structural shift continues." },
        ],
      ],
      [
        [
          {
            text: "The U.S./international split held near 60/40, ",
            bold: true,
          },
          { text: "consistent with the full-year FY2021 mix." },
        ],
      ],
    ],
    { spaceAfter: 3 },
  );

  sourceLine(
    s,
    "Source: Q2 FY2022 earnings release (quarter ended September 30, 2021).",
    5.15,
  );
}

// ============================================================
// SLIDE 13 — MOBILE (column chart)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  titleMotif(
    s,
    0.5,
    0.42,
    "Mobile net revenue nearly doubled, led by Social Point's live-service titles",
  );
  chartSubtitle(
    s,
    0.8,
    1.18,
    "Mobile net revenue, Q2 FY2021 vs Q2 FY2022 ($M)",
  );

  s.addChart(
    pres.charts.BAR,
    [
      {
        name: "Mobile net revenue ($M)",
        labels: ["Q2 FY2021", "Q2 FY2022"],
        values: [61, 115],
      },
    ],
    {
      x: 0.5,
      y: 1.5,
      w: 5.7,
      h: 3.35,
      barDir: "col",
      chartColors: [C.ACCENT],
      chartArea: { fill: { color: C.WHITE }, roundedCorners: false },
      plotArea: { fill: { color: C.WHITE } },
      barGapWidthPct: 80,
      showValue: true,
      dataLabelColor: C.TEXT,
      dataLabelFontFace: FONT_B,
      dataLabelFontSize: 12,
      dataLabelPosition: "outEnd",
      catAxisLabelColor: C.MUTED,
      catAxisLabelFontSize: 11,
      catAxisLabelFontFace: FONT_B,
      valAxisLabelColor: C.MUTED,
      valAxisLabelFontSize: 9,
      valAxisHidden: false,
      valAxisMaxVal: 130,
      valGridLine: { color: C.GRID, size: 0.5, style: "dash" },
      catGridLine: { style: "none" },
      showLegend: false,
      showTitle: false,
    },
  );

  const rx = 6.55,
    rw = 3.0;
  richBullets(s, rx, 1.55, rw, 2.6, [
    [
      [
        { text: "Mobile net revenue grew 89% year over year, ", bold: true },
        { text: "the fastest-growing platform in the quarter." },
      ],
    ],
    "Growth was led by Social Point's live-service mobile portfolio and continued in-game spending.",
    "Mobile deepens the recurrent-revenue mix and broadens reach beyond console and PC.",
  ]);

  sourceLine(
    s,
    'Source: Q2 FY2022 Form 10-Q. Mobile is reported within "PC and other."',
    5.15,
  );
}

// ============================================================
// SLIDE 14 — QUOTE
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.DARK };
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0,
    y: 0,
    w: 0.28,
    h: 5.625,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });

  // big quotation mark motif
  s.addText("\u201C", {
    x: 0.7,
    y: 0.6,
    w: 2,
    h: 1.6,
    fontSize: 140,
    fontFace: FONT_H,
    bold: true,
    color: C.ACCENT,
    align: "left",
    valign: "top",
    margin: 0,
  });

  s.addText("We are entering our strongest development pipeline ever.", {
    x: 1.0,
    y: 2.0,
    w: 8.2,
    h: 1.8,
    fontSize: 34,
    fontFace: FONT_H,
    italic: true,
    color: C.WHITE,
    align: "left",
    valign: "middle",
    margin: 0,
    lineSpacingMultiple: 1.1,
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 1.05,
    y: 3.95,
    w: 1.4,
    h: 0.03,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  s.addText(
    "— Strauss Zelnick, Chairman & CEO, on Take-Two's multi-year slate",
    {
      x: 1.0,
      y: 4.1,
      w: 8.2,
      h: 0.6,
      fontSize: 14,
      fontFace: FONT_B,
      color: C.MUTED_DK,
      align: "left",
      valign: "top",
      margin: 0,
    },
  );
}

// ============================================================
// SLIDE 15 — CLOSING
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.DARK };
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0,
    y: 0,
    w: 0.28,
    h: 5.625,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 0.95,
    w: 0.18,
    h: 0.18,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  s.addText("CLOSING", {
    x: 1.2,
    y: 0.87,
    w: 6,
    h: 0.4,
    fontSize: 12,
    fontFace: FONT_B,
    bold: true,
    color: C.MUTED_DK,
    charSpacing: 6,
    align: "left",
    valign: "middle",
    margin: 0,
  });

  s.addText("A record year and a deliberate investment phase", {
    x: 0.9,
    y: 1.4,
    w: 8.4,
    h: 1.0,
    fontSize: 32,
    fontFace: FONT_H,
    bold: true,
    color: C.WHITE,
    align: "left",
    valign: "top",
    margin: 0,
    lineSpacingMultiple: 1.0,
  });

  // three takeaway cards (dark panels)
  const cards = [
    {
      h: "Record FY2021",
      t: "FY2021 delivered record revenue ($3.37B), net income ($589M), and margins, on a model now majority-recurrent.",
      c: C.ACCENT,
    },
    {
      h: "Funding growth internally",
      t: "The balance sheet — $2.7B in cash and investments, $912M operating cash flow — funds growth internally.",
      c: C.GOLD,
    },
    {
      h: "Investing for the slate",
      t: "H1 FY2022 reflects deliberate investment ahead of the strongest pipeline in company history.",
      c: C.TEAL,
    },
  ];
  const cy = 2.75,
    ch = 1.95,
    gap = 0.25;
  const cw = (9.0 - 2 * gap) / 3;
  cards.forEach((card, i) => {
    const x = 0.9 + i * (cw + gap);
    s.addShape(pres.shapes.RECTANGLE, {
      x,
      y: cy,
      w: cw,
      h: ch,
      fill: { color: C.PANEL },
      line: { color: C.MID, width: 0.75 },
      shadow: makeCardShadow(),
    });
    s.addShape(pres.shapes.RECTANGLE, {
      x,
      y: cy,
      w: cw,
      h: 0.09,
      fill: { color: card.c },
      line: { type: "none" },
    });
    s.addText(card.h, {
      x: x + 0.22,
      y: cy + 0.22,
      w: cw - 0.4,
      h: 0.4,
      fontSize: 14,
      fontFace: FONT_H,
      bold: true,
      color: C.WHITE,
      align: "left",
      valign: "middle",
      margin: 0,
    });
    s.addText(card.t, {
      x: x + 0.22,
      y: cy + 0.68,
      w: cw - 0.4,
      h: ch - 0.85,
      fontSize: 11,
      fontFace: FONT_B,
      color: C.MUTED_DK,
      align: "left",
      valign: "top",
      margin: 0,
      lineSpacingMultiple: 1.1,
    });
  });

  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.9,
    y: 5.05,
    w: 1.4,
    h: 0.03,
    fill: { color: C.ACCENT },
    line: { type: "none" },
  });
  s.addText("Take-Two Interactive Software, Inc. · Nasdaq: TTWO", {
    x: 0.9,
    y: 5.15,
    w: 8.2,
    h: 0.35,
    fontSize: 11,
    fontFace: FONT_B,
    bold: true,
    color: C.WHITE,
    align: "left",
    valign: "middle",
    margin: 0,
  });
  s.addText("Source: FY2021 10-K; Q2 FY2022 earnings release.", {
    x: 0.9,
    y: 5.42,
    w: 8.2,
    h: 0.25,
    fontSize: 8.5,
    fontFace: FONT_B,
    italic: true,
    color: C.MUTED_DK,
    align: "left",
    valign: "top",
    margin: 0,
  });
}

// ---- Write file ----
const outPath =
  "/Users/jackzheng/pptx_ablations/outputs/ttwo_glm5.2_pptx-skill.pptx";
pres
  .writeFile({ fileName: outPath })
  .then((fn) => {
    console.log("Wrote: " + fn);
  })
  .catch((err) => {
    console.error("Error writing pptx:", err);
    process.exit(1);
  });
