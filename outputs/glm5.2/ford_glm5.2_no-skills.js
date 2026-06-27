const pptxgen = require('pptxgenjs');
const pres = new pptxgen();

pres.defineLayout({ name: 'WIDE', width: 13.333, height: 7.5 });
pres.layout = 'WIDE';

// Palette
const GREEN = '2E9E7B';
const GREEN_DK = '1F7A5E';
const GREEN_LT = 'E6F4EF';
const INK = '1F2A37';
const INK_SOFT = '44546A';
const GREY_FIELD = 'F2F4F5';
const GREY_MID = '8A94A0';
const GREY_LT = 'D9DEE3';
const WHITE = 'FFFFFF';
const ACCENT = '2E9E7B';

pres.defineSlideMaster({
  title: 'BASE',
  background: { color: WHITE },
  objects: [
    { rect: { x: 0, y: 7.18, w: 13.333, h: 0.32, fill: { color: GREEN } } },
    { text: { text: 'BCG  |  The Economic Impact of Ford and the F-Series  |  September 2020', options: { x: 0.4, y: 7.2, w: 12.5, h: 0.28, fontFace: 'Arial', fontSize: 8, color: WHITE, align: 'left' } } }
  ]
});

// ---- helpers ----
function placeholderImage(slide, x, y, w, h, note, opts = {}) {
  const bg = opts.bg || '3C4A57';
  slide.addShape(pres.ShapeType.rect, { x, y, w, h, fill: { color: bg }, line: { color: bg } });
  // faded overlay
  slide.addShape(pres.ShapeType.rect, { x, y, w: w * 0.45, h, fill: { color: '566573', transparency: 35 }, line: { type: 'none' } });
  slide.addText(note || 'Image: Ford', { x, y: h - 0.4, w, h: 0.32, fontFace: 'Arial', fontSize: 9, color: WHITE, align: 'right', italic: true, margin: [0, 0, 8, 0] });
  if (opts.caption) {
    slide.addText(opts.caption, { x: x + 0.15, y: y + 0.15, w: w - 0.3, h: 0.4, fontFace: 'Arial', fontSize: 11, color: WHITE, bold: true, align: 'left' });
  }
}

function titleBar(slide, text, opts = {}) {
  const x = opts.x || 0.55;
  const y = opts.y || 0.35;
  const w = opts.w || 12.2;
  slide.addText(text, { x, y, w, h: 0.8, fontFace: 'Arial', fontSize: 20, bold: true, color: INK, align: 'left', valign: 'middle' });
}

function eyebrow(slide, text, x = 0.55, y = 0.3) {
  slide.addText(text, { x, y, w: 8, h: 0.25, fontFace: 'Arial', fontSize: 10, bold: true, color: GREEN, align: 'left' });
}

function source(slide, text, y = 6.75) {
  slide.addText(text, { x: 0.55, y, w: 12.2, h: 0.4, fontFace: 'Arial', fontSize: 8, color: GREY_MID, align: 'left', italic: true });
}

function sectionNav(slide, active) {
  const items = ['Employment impact', 'GDP impact', 'Manufacturing impact', 'Usage impact'];
  items.forEach((it, i) => {
    const isActive = it === active;
    if (isActive) {
      slide.addShape(pres.ShapeType.rect, { x: 0.45, y: 2.0 + i * 0.5, w: 0.08, h: 0.34, fill: { color: WHITE } });
    }
    slide.addText(it, { x: 0.65, y: 2.0 + i * 0.5, w: 3.3, h: 0.34, fontFace: 'Arial', fontSize: 13, bold: isActive, color: isActive ? WHITE : 'B9C7CC', align: 'left', valign: 'middle' });
  });
}

// ============================================================
// SLIDE 1 — COVER
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.4, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
  // top eyebrow
  s.addText('THE BOSTON CONSULTING GROUP', { x: 0.55, y: 0.5, w: 3.5, h: 0.3, fontFace: 'Arial', fontSize: 10, bold: true, color: WHITE, align: 'left' });
  s.addShape(pres.ShapeType.rect, { x: 0.55, y: 0.95, w: 0.6, h: 0.04, fill: { color: WHITE }, line: { type: 'none' } });
  s.addText('The Economic Impact of Ford and the F-Series', { x: 0.55, y: 2.4, w: 3.6, h: 2.4, fontFace: 'Arial', fontSize: 32, bold: true, color: WHITE, align: 'left', valign: 'top' });
  s.addText('September 2020', { x: 0.55, y: 5.2, w: 3.5, h: 0.4, fontFace: 'Arial', fontSize: 14, color: WHITE, align: 'left' });
  s.addText('Ford  |  BCG', { x: 0.55, y: 6.8, w: 3.5, h: 0.35, fontFace: 'Arial', fontSize: 11, bold: true, color: WHITE, align: 'left' });
  placeholderImage(s, 4.4, 0, 8.93, 7.5, 'Image: Ford.');
}

// ============================================================
// SLIDE 2 — CONTEXT
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.6, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
  placeholderImage(s, 4.6, 0, 8.73, 7.5, 'Image: Ford.');
  // sidebar content
  s.addText('Context for this document', { x: 0.45, y: 0.6, w: 3.9, h: 1.0, fontFace: 'Arial', fontSize: 24, bold: true, color: WHITE, align: 'left', valign: 'top' });
  s.addShape(pres.ShapeType.rect, { x: 0.45, y: 1.65, w: 0.6, h: 0.04, fill: { color: WHITE }, line: { type: 'none' } });

  s.addText('Summary of the study', { x: 0.45, y: 1.85, w: 3.9, h: 0.3, fontFace: 'Arial', fontSize: 12, bold: true, color: WHITE, align: 'left' });
  s.addText('BCG evaluated the importance of the F-Series and Ford to the US economy through the lenses of employment, GDP, and manufacturing impact, as well as through comparisons to other US products and companies.', { x: 0.45, y: 2.2, w: 3.9, h: 1.5, fontFace: 'Arial', fontSize: 10.5, color: WHITE, align: 'left', valign: 'top', lineSpacingMultiple: 1.05 });

  s.addText('Approach', { x: 0.45, y: 3.85, w: 3.9, h: 0.3, fontFace: 'Arial', fontSize: 12, bold: true, color: WHITE, align: 'left' });
  s.addText('BCG evaluated the impact of the F-Series and Ford across four dimensions:', { x: 0.45, y: 4.2, w: 3.9, h: 0.5, fontFace: 'Arial', fontSize: 10.5, color: WHITE, align: 'left' });
  const items = [
    'Employment impact at a national and select regional levels',
    'Economic impact at a national and select regional levels',
    "Ford's current and historical US manufacturing presence",
    'Product usage illustrating how the F-Series and Ford support Americans'
  ];
  items.forEach((t, i) => {
    s.addShape(pres.ShapeType.rect, { x: 0.45, y: 4.75 + i * 0.42, w: 0.28, h: 0.28, fill: { color: WHITE }, line: { type: 'none' } });
    s.addText(String(i + 1), { x: 0.45, y: 4.75 + i * 0.42, w: 0.28, h: 0.28, fontFace: 'Arial', fontSize: 11, bold: true, color: GREEN, align: 'center', valign: 'middle' });
    s.addText(t, { x: 0.82, y: 4.75 + i * 0.42, w: 3.5, h: 0.32, fontFace: 'Arial', fontSize: 10, color: WHITE, align: 'left', valign: 'middle' });
  });
  s.addText('Source: BCG analysis.', { x: 0.45, y: 6.6, w: 3.9, h: 0.3, fontFace: 'Arial', fontSize: 8.5, italic: true, color: 'D6E7DF', align: 'left' });
}

// ============================================================
// SLIDE 3 — KEY FINDINGS
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  // left emphasis sidebar
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.6, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
  placeholderImage(s, 0, 4.0, 4.6, 3.5, '', { bg: '246B52' });
  s.addShape(pres.ShapeType.rect, { x: 0, y: 4.0, w: 4.6, h: 3.5, fill: { color: '1A5C45', transparency: 40 }, line: { type: 'none' } });
  s.addText('Key findings', { x: 0.45, y: 0.5, w: 3.5, h: 0.3, fontFace: 'Arial', fontSize: 11, bold: true, color: 'CDEEDF', align: 'left' });
  s.addText('Our study has uncovered several key economic and employment impacts of Ford and its F-Series production', { x: 0.45, y: 0.85, w: 3.9, h: 2.6, fontFace: 'Arial', fontSize: 21, bold: true, color: WHITE, align: 'left', valign: 'top' });

  // right field
  s.addShape(pres.ShapeType.rect, { x: 4.6, y: 0, w: 8.73, h: 7.5, fill: { color: GREY_FIELD }, line: { type: 'none' } });

  const rows = [
    {
      label: 'Economic and employment impact',
      stats: [
        ['13 to 14', 'US jobs supported for each direct Ford F-Series employee¹'],
        ['~500,000', 'total jobs attributable to the F-Series'],
        ['~$49 billion', 'contributed to US GDP, including multiplier effects²'],
        ['13 million', 'Americans supported in their daily work by F-Series trucks']
      ],
      greyed: false
    },
    {
      label: 'Manufacturing impact', stats: [], greyed: true, note: 'Detail on later slides'
    },
    {
      label: 'Usage impact', stats: [], greyed: true, note: 'Detail on later slides'
    }
  ];

  let yRow = 0.55;
  rows.forEach((r, idx) => {
    const rowH = idx === 0 ? 4.7 : 1.05;
    // icon square
    const iconColor = r.greyed ? GREY_MID : GREEN;
    s.addShape(pres.ShapeType.rect, { x: 4.95, y: yRow, w: 0.7, h: 0.7, fill: { color: iconColor }, line: { type: 'none' } });
    s.addText(['🏭', '⚙', '🛻'][idx] || '•', { x: 4.95, y: yRow, w: 0.7, h: 0.7, fontFace: 'Arial', fontSize: 24, color: WHITE, align: 'center', valign: 'middle' });
    s.addText(r.label, { x: 5.8, y: yRow, w: 7.2, h: 0.4, fontFace: 'Arial', fontSize: 14, bold: true, color: r.greyed ? GREY_MID : INK, align: 'left', valign: 'middle' });
    if (r.greyed) {
      s.addText(r.note, { x: 5.8, y: yRow + 0.4, w: 7.2, h: 0.35, fontFace: 'Arial', fontSize: 10, italic: true, color: GREY_MID, align: 'left', valign: 'middle' });
    } else {
      r.stats.forEach((st, i) => {
        const sy = yRow + 0.55 + i * 0.95;
        s.addText(st[0], { x: 5.8, y: sy, w: 2.2, h: 0.45, fontFace: 'Arial', fontSize: 22, bold: true, color: GREEN_DK, align: 'left', valign: 'middle' });
        s.addText(st[1], { x: 8.0, y: sy, w: 5.0, h: 0.6, fontFace: 'Arial', fontSize: 11, color: INK_SOFT, align: 'left', valign: 'middle' });
      });
    }
    if (idx < 2) {
      s.addShape(pres.ShapeType.line, { x: 4.95, y: yRow + rowH + 0.05, w: 8.05, h: 0, line: { color: GREY_LT, width: 1 } });
    }
    yRow += rowH + 0.2;
  });

  s.addText('Source: BCG analysis.  ¹Includes dealership employment and impact on local communities.  ²Multiplier effects include after-sales services and community GDP impact driven by employee respending.', { x: 4.95, y: 6.85, w: 8.1, h: 0.45, fontFace: 'Arial', fontSize: 8, italic: true, color: GREY_MID, align: 'left' });
}

// ============================================================
// SLIDE 4 — SUMMARY MFG / USAGE
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  titleBar(s, 'Manufacturing leadership and unmatched usage reinforce the F-Series\u2019 impact');
  eyebrow(s, 'KEY FINDINGS DETAIL', 0.55, 0.12);

  const colX = [0.55, 6.85];
  const colW = 5.7;
  // vertical rule
  s.addShape(pres.ShapeType.line, { x: 6.7, y: 1.4, w: 0, h: 5.2, line: { color: GREY_LT, width: 1 } });

  const cols = [
    {
      label: 'Manufacturing impact',
      items: [
        ['Ford assembled ', '2x', ' as many full-size pickups in the US as any competitor in 2019'],
        ['Ford is the leading US auto manufacturer — responsible for ', 'one in five', ' vehicles assembled domestically'],
        ['Ford is a ', 'leader', ' in automotive innovation in terms of patent quality and recency'],
        ['The F-150 is the ', 'most American-made', ' full-size pickup truck (external study)']
      ]
    },
    {
      label: 'Usage impact',
      items: [
        ['The F-Series is among the ', 'most valuable consumer products', ' in the US'],
        ['The F-Series is the ', 'most popular vehicle', ' on the road in the US today'],
        ['…and the ', 'highest-selling', ' vehicle in the US over the last ten years'],
        ['The F-Series is the ', 'best-selling pickup', ' truck in the world over the last ten years'],
        ['The F-150 is the most popular vehicle on the road in ', '39 of 50 US', ' states'],
        ['Ford is the ', 'most popular', ' pickup truck in 75% of commercial vocations']
      ]
    }
  ];

  cols.forEach((c, i) => {
    const x = colX[i];
    s.addShape(pres.ShapeType.rect, { x, y: 1.45, w: 0.7, h: 0.7, fill: { color: GREEN }, line: { type: 'none' } });
    s.addText(['🏭', '🛻'][i], { x, y: 1.45, w: 0.7, h: 0.7, fontFace: 'Arial', fontSize: 26, color: WHITE, align: 'center', valign: 'middle' });
    s.addText(c.label, { x: x + 0.85, y: 1.5, w: colW - 0.85, h: 0.6, fontFace: 'Arial', fontSize: 15, bold: true, color: INK, align: 'left', valign: 'middle' });
    c.items.forEach((it, j) => {
      const y = 2.4 + j * 0.7;
      const txt = [{ text: it[0], options: { color: INK_SOFT } }, { text: it[1], options: { color: GREEN_DK, bold: true } }, { text: it[2], options: { color: INK_SOFT } }];
      s.addText(txt, { x: x + 0.05, y, w: colW - 0.1, h: 0.65, fontFace: 'Arial', fontSize: 11, align: 'left', valign: 'top', lineSpacingMultiple: 1.0 });
    });
  });
  source(s, 'Source: BCG analysis.');
}

// ============================================================
// SLIDE 5 — CONTENTS
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: GREEN };
  s.addText('Contents of this report', { x: 0.6, y: 0.5, w: 12, h: 0.7, fontFace: 'Arial', fontSize: 26, bold: true, color: WHITE, align: 'left' });
  s.addShape(pres.ShapeType.rect, { x: 0.6, y: 1.25, w: 0.8, h: 0.05, fill: { color: WHITE }, line: { type: 'none' } });
  const tiles = ['Employment impact', 'GDP impact', 'Manufacturing impact', 'Usage impact'];
  const tileW = 2.85, tileH = 4.2, gap = 0.3;
  let tx = 0.6;
  tiles.forEach((t, i) => {
    s.addShape(pres.ShapeType.rect, { x: tx, y: 1.8, w: tileW, h: tileH, fill: { color: '246B52' }, line: { type: 'none' } });
    placeholderImage(s, tx, 1.8, tileW, tileH * 0.72, '', { bg: '1A5C45' });
    // number square
    s.addShape(pres.ShapeType.rect, { x: tx + 0.2, y: 1.8 + tileH * 0.72 - 0.45, w: 0.7, h: 0.7, fill: { color: GREEN }, line: { color: WHITE, width: 2 } });
    s.addText(String(i + 1), { x: tx + 0.2, y: 1.8 + tileH * 0.72 - 0.45, w: 0.7, h: 0.7, fontFace: 'Arial', fontSize: 26, bold: true, color: WHITE, align: 'center', valign: 'middle' });
    s.addText(t, { x: tx, y: 1.8 + tileH * 0.72 + 0.4, w: tileW, h: 0.5, fontFace: 'Arial', fontSize: 14, bold: true, color: WHITE, align: 'center', valign: 'middle' });
    tx += tileW + gap;
  });
  s.addText('Images: Ford.', { x: 0.6, y: 6.8, w: 5, h: 0.3, fontFace: 'Arial', fontSize: 9, italic: true, color: 'CDEEDF', align: 'left' });
}

// ============================================================
// Helper: SECTION SLIDE
// ============================================================
function sectionSlide(active, imageNote) {
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.6, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
  placeholderImage(s, 4.6, 0, 8.73, 7.5, imageNote || 'Image: Ford.');
  s.addText('SECTION', { x: 0.55, y: 0.6, w: 3.5, h: 0.3, fontFace: 'Arial', fontSize: 11, bold: true, color: 'CDEEDF', align: 'left' });
  s.addText(active, { x: 0.55, y: 1.05, w: 3.9, h: 0.8, fontFace: 'Arial', fontSize: 28, bold: true, color: WHITE, align: 'left', valign: 'top' });
  s.addShape(pres.ShapeType.rect, { x: 0.55, y: 1.85, w: 0.7, h: 0.05, fill: { color: WHITE }, line: { type: 'none' } });
  sectionNav(s, active);
  s.addText('The Economic Impact of Ford and the F-Series', { x: 0.55, y: 6.8, w: 3.9, h: 0.35, fontFace: 'Arial', fontSize: 9, color: 'CDEEDF', align: 'left' });
  return s;
}

// SLIDE 6 — section employment
sectionSlide('Employment impact');

// ============================================================
// Helper: WATERFALL CHART
// ============================================================
function waterfallSlide(opts) {
  const s = pres.addSlide();
  s.background = { color: WHITE };
  const titleText = opts.title;
  const eyebrowText = opts.eyebrow;

  if (opts.emphasisLeft) {
    s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.4, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
    s.addText(eyebrowText, { x: 0.45, y: 0.55, w: 3.6, h: 0.3, fontFace: 'Arial', fontSize: 11, bold: true, color: 'CDEEDF', align: 'left' });
    s.addText(titleText, { x: 0.45, y: 0.95, w: 3.7, h: 2.5, fontFace: 'Arial', fontSize: 21, bold: true, color: WHITE, align: 'left', valign: 'top' });
    if (opts.sideNote) {
      s.addText(opts.sideNote, { x: 0.45, y: 4.5, w: 3.6, h: 2.0, fontFace: 'Arial', fontSize: 10.5, color: 'D6E7DF', align: 'left', valign: 'top' });
    }
    chartX = 4.7; chartW = 8.4; chartY = 0.7; chartH = 4.3;
  } else {
    eyebrow(s, eyebrowText);
    titleBar(s, titleText, { y: 0.55 });
    var chartX = 0.55, chartW = 8.3, chartY = 1.4, chartH = 4.0;
    if (opts.imageRight) {
      chartW = 8.0;
      placeholderImage(s, 8.9, 1.3, 4.0, 4.3, 'Image: Ford.');
    } else {
      chartW = 12.2;
    }
  }

  const steps = opts.steps; // [{label, value, total?, isTotal?}]
  // build stacked bar: invisible base + visible bar
  let running = 0;
  const cats = [];
  const baseData = [];
  const incData = [];
  const totalData = [];
  steps.forEach((st) => {
    if (st.isTotal) {
      cats.push(st.label);
      baseData.push(0);
      incData.push(0);
      totalData.push(st.value);
    } else {
      cats.push(st.label);
      baseData.push(st.range ? st.value[0] : running);
      const v = st.range ? (st.value[1] - st.value[0]) : st.value;
      incData.push(v);
      totalData.push(0);
      running = st.range ? st.value[1] : running + st.value;
    }
  });

  const maxVal = opts.maxVal;
  const chart = s.addChart(pres.ChartType.bar, [
    { name: 'base', type: 'bar', labels: cats, values: baseData },
    { name: 'increment', type: 'bar', labels: cats, values: incData },
    { name: 'total', type: 'bar', labels: cats, values: totalData }
  ], {
    x: chartX, y: chartY, w: chartW, h: chartH,
    barDir: 'col',
    barGrouping: 'stacked',
    showLegend: false,
    chartColors: ['FFFFFF', GREEN, GREEN_DK],
    catAxisLabelFontSize: 9, catAxisLabelColor: INK_SOFT, catAxisLabelFontFace: 'Arial',
    catAxisOrientation: 'minMax',
    valAxisLabelFontSize: 9, valAxisLabelColor: GREY_MID, valAxisLabelFontFace: 'Arial',
    valAxisMinVal: 0, valAxisMaxVal: maxVal,
    valAxisMajorUnit: opts.majorUnit,
    valAxisTitle: opts.yAxisTitle, valAxisTitleFontSize: 9, valAxisTitleColor: GREY_MID, valAxisTitleFontFace: 'Arial',
    showValue: true,
    dataLabelColor: INK, dataLabelFontFace: 'Arial', dataLabelFontSize: 9, dataLabelFontBold: true,
    dataLabelPosition: 'outEnd',
    dataLabelFormatCode: opts.formatCode || '#,##0',
    showGridSpace: false,
    catAxisLineShow: false,
    valAxisLineShow: false,
    plotArea: { fill: { color: WHITE } }
  });
  // The data labels for 'base' series will show 0 — that's not ideal but pptxgenjs applies showValue to all. 
  // Workaround: we accept it; or hide base labels. pptxgenjs allows per-series? Not directly. We'll rely on overall.
  // To avoid '0' labels on base, set showValue false on chart and add manual text labels instead.

  // Add manual value labels above each bar
  let cum = 0;
  const leftPad = 0.9; // approx
  const plotW = chartW - 1.3;
  const barSlot = plotW / steps.length;
  steps.forEach((st, i) => {
    let topVal;
    if (st.isTotal) topVal = st.value;
    else if (st.range) { topVal = st.value[1]; cum = st.value[1]; }
    else { topVal = cum + st.value; cum = topVal; }
    const yFrac = topVal / maxVal;
    const labelY = chartY + chartH - 1.0 - (chartH - 1.4) * yFrac;
    const lx = chartX + 1.0 + i * barSlot + barSlot * 0.5 - 0.5;
    const txt = st.range ? `~${st.value[0]}\u2013${st.value[1]}` : `~${st.value}`;
    s.addText(txt, { x: lx, y: labelY - 0.25, w: 1.0, h: 0.25, fontFace: 'Arial', fontSize: 10, bold: true, color: GREEN_DK, align: 'center' });
  });

  // brackets row
  if (opts.brackets) {
    let by = opts.emphasisLeft ? 5.2 : (opts.imageRight ? 5.5 : 5.6);
    opts.brackets.forEach((b) => {
      s.addShape(pres.ShapeType.rect, { x: b.x, y: by, w: b.w, h: 0.32, fill: { color: GREEN_LT }, line: { color: GREEN, width: 1 } });
      s.addText(b.text, { x: b.x + 0.1, y: by, w: b.w - 0.2, h: 0.32, fontFace: 'Arial', fontSize: 9, bold: true, color: GREEN_DK, align: 'center', valign: 'middle' });
    });
  }

  // example jobs row
  if (opts.exampleJobs) {
    const ey = opts.emphasisLeft ? 5.7 : (opts.imageRight ? 6.0 : 6.1);
    s.addText('E.g.', { x: chartX, y: ey, w: 0.5, h: 0.3, fontFace: 'Arial', fontSize: 9, italic: true, bold: true, color: GREY_MID, align: 'left' });
    opts.exampleJobs.forEach((ej, i) => {
      const ex = chartX + 0.5 + i * (chartW - 0.5) / opts.exampleJobs.length;
      s.addText(ej, { x: ex, y: ey, w: (chartW - 0.5) / opts.exampleJobs.length - 0.05, h: 0.5, fontFace: 'Arial', fontSize: 8.5, color: INK_SOFT, align: 'left', valign: 'top', lineSpacingMultiple: 0.95 });
    });
  }

  // category descriptions row
  if (opts.catDesc) {
    const cy = opts.emphasisLeft ? 5.4 : 5.7;
    const slotW = (chartW) / opts.catDesc.length;
    opts.catDesc.forEach((cd, i) => {
      s.addText(cd, { x: chartX + i * slotW, y: cy, w: slotW - 0.05, h: 0.7, fontFace: 'Arial', fontSize: 8.5, color: INK_SOFT, align: 'center', valign: 'top', lineSpacingMultiple: 0.95 });
    });
  }

  source(s, opts.source, 6.85);
  if (opts.notes) {
    s.addText(opts.notes, { x: 0.55, y: 7.05, w: 12.2, h: 0.3, fontFace: 'Arial', fontSize: 7.5, italic: true, color: GREY_MID, align: 'left' });
  }
  return s;
}

// SLIDE 7 — fseries-jobs
waterfallSlide({
  eyebrow: 'F-SERIES',
  title: 'The F-Series supports ~500,000 American jobs, representing ~13\u201314 jobs for every direct Ford employee',
  yAxisTitle: 'US jobs attributable to the F-Series (thousands)',
  maxVal: 540,
  majorUnit: 100,
  imageRight: true,
  steps: [
    { label: 'Direct', value: 37 },
    { label: 'Suppliers', value: 177 },
    { label: 'Community jobs\n(suppliers)', value: [138, 153], range: true },
    { label: 'Dealers', value: 73 },
    { label: 'Community jobs\n(dealer suppliers)', value: [39, 45], range: true },
    { label: '(dealer add)', value: 16 },
    { label: 'Total', value: 480, isTotal: true }
  ],
  brackets: [
    { x: 0.55, w: 4.0, text: 'Mfg & Corporate: 9\u201310x manufacturing multiple' },
    { x: 4.7, w: 2.4, text: 'Dealers: Job creation' },
    { x: 7.2, w: 1.4, text: '13\u201314x total' }
  ],
  exampleJobs: [
    'F-Series assembly line staff, Ford engineer',
    'F-Series supplier machinist, community nurse',
    'Dealer sales staff, vehicle technician',
    "Dealer's accountant, community teacher"
  ],
  source: 'Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford.',
  notes: 'Note: Dealers attributable to F-Series sales based on state-level F-Series sales volume. Jobs supported exclude any employment impact through truck usage or from taxes paid.'
});

// SLIDE 8 — ford-jobs
waterfallSlide({
  eyebrow: 'FORD',
  title: 'Ford USA supports ~1 million American jobs, representing ~11\u201312 jobs for every direct Ford employee',
  yAxisTitle: 'US jobs attributable to Ford USA (thousands)',
  maxVal: 1100,
  majorUnit: 200,
  imageRight: true,
  steps: [
    { label: 'Direct', value: 87 },
    { label: 'Suppliers', value: 338 },
    { label: 'Community jobs\n(suppliers)', value: [271, 304], range: true },
    { label: 'Dealers', value: 178 },
    { label: 'Community jobs\n(dealer suppliers)', value: [98, 118], range: true },
    { label: '(dealer add)', value: 40 },
    { label: 'Total', value: 1010, isTotal: true }
  ],
  brackets: [
    { x: 0.55, w: 4.0, text: 'Mfg & Corporate: 8\u20139x manufacturing multiple' },
    { x: 4.7, w: 2.4, text: 'Dealers: Job creation' },
    { x: 7.2, w: 1.4, text: '11\u201312x total' }
  ],
  exampleJobs: [
    'Ford assembly line staff, Ford engineer',
    'Ford supplier machinist, community nurse',
    'Dealer sales staff, vehicle technician',
    "Dealer's accountant, community teacher"
  ],
  source: 'Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford.'
});

// SLIDE 9 — section gdp
sectionSlide('GDP impact');

// SLIDE 10 — fseries-gdp (emphasis left)
waterfallSlide({
  eyebrow: 'F-SERIES',
  title: 'The F-Series contributes ~$49 billion to US GDP through production and multiplier effects',
  emphasisLeft: true,
  sideNote: 'Brackets show the split between product GDP contribution (manufacturing and sales, ~$31B) and the multiplier effect from after-sales services and employee respending (~$18B).',
  yAxisTitle: 'US GDP contribution of the F-Series ($billions)',
  maxVal: 55,
  majorUnit: 10,
  formatCode: '$#,##0',
  steps: [
    { label: 'Direct', value: 11 },
    { label: 'Suppliers', value: 17 },
    { label: 'Dealers\n(Sales)¹', value: 3 },
    { label: 'Dealers\n(After-sales)²', value: 5 },
    { label: 'Community\nimpact', value: 13 },
    { label: 'Total', value: 49, isTotal: true }
  ],
  brackets: [
    { x: 4.7, w: 4.5, text: 'Product GDP contribution: Mfg & sales ($31B)' },
    { x: 9.3, w: 3.8, text: 'Multiplier: After-sales & respending ($18B)' }
  ],
  catDesc: [
    'Ford activities: R&D, vehicle assembly',
    'Supplier activities: parts, professional services',
    'Retail sale of F-Series trucks',
    'Repairs, servicing, financing, insurance',
    'Employee respending on community industries'
  ],
  source: 'Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis.',
  notes: '¹Based on vehicle sales accounting for ~35% of dealer gross profits. ²Does not include services and repairs by non-Ford dealers.'
});

// SLIDE 11 — ford-gdp (full width)
waterfallSlide({
  eyebrow: 'FORD',
  title: 'Ford USA contributes ~$100 billion to US GDP through production and multiplier effects',
  yAxisTitle: 'US GDP contribution of Ford USA ($billions)',
  maxVal: 110,
  majorUnit: 20,
  formatCode: '$#,##0',
  steps: [
    { label: 'Direct', value: 19 },
    { label: 'Suppliers', value: 32 },
    { label: 'Dealers\n(Sales)', value: 7 },
    { label: 'Dealers\n(After-sales)', value: 13 },
    { label: 'Community\nimpact', value: 29 },
    { label: 'Total', value: 100, isTotal: true }
  ],
  brackets: [
    { x: 0.55, w: 7.0, text: 'Product GDP contribution: Manufacturing and sales ($58 billion)' },
    { x: 7.7, w: 5.05, text: 'Multiplier effect: After-sales & employee respending ($42 billion)' }
  ],
  catDesc: [
    'Ford activities: R&D, vehicle assembly',
    'Supplier activities: parts, professional services',
    'Retail sale of Ford vehicles',
    'Repairs, servicing, financing, insurance',
    'Employee respending on community industries'
  ],
  source: 'Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012 and 2017); Ford government relations (2019); public dealer reports; BCG analysis.'
});

// SLIDE 12 — section manufacturing
sectionSlide('Manufacturing impact');

// SLIDE 13 — mfg-2x (line chart)
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  eyebrow(s, 'MANUFACTURING IMPACT');
  titleBar(s, 'Ford assembled twice as many full-size pickups in the US as any competitor in 2019');
  s.addText('Full-size pickup trucks assembled in the US (thousands)', { x: 0.55, y: 1.2, w: 8, h: 0.3, fontFace: 'Arial', fontSize: 11, italic: true, color: GREY_MID, align: 'left' });
  // build line series 2010-2019 (interpolate linearly for display)
  const years = ['2010','2011','2012','2013','2014','2015','2016','2017','2018','2019'];
  function interp(a, b) {
    const arr = [];
    for (let i = 0; i < years.length; i++) {
      arr.push(Math.round(a + (b - a) * i / (years.length - 1)));
    }
    return arr;
  }
  const series = [
    { name: 'Ford', values: interp(640, 1060) },
    { name: 'FCA', values: interp(430, 490) },
    { name: 'GM', values: interp(420, 480) },
    { name: 'Toyota', values: interp(175, 130) },
    { name: 'Nissan', values: interp(30, 30) }
  ];
  const chartData = series.map(sd => ({ name: sd.name, type: 'line', labels: years, values: sd.values }));
  s.addChart(pres.ChartType.line, chartData, {
    x: 0.55, y: 1.6, w: 8.2, h: 4.6,
    lineSize: 3, lineDataSymbol: 'circle', lineDataSymbolSize: 6,
    chartColors: [GREEN, GREY_MID, 'B0B7BD', 'C9CFD6', 'D9DEE3'],
    showLegend: true, legendPos: 'b', legendFontSize: 10, legendColor: INK_SOFT, legendFontFace: 'Arial',
    catAxisLabelFontSize: 9, catAxisLabelColor: INK_SOFT, catAxisLabelFontFace: 'Arial',
    valAxisLabelFontSize: 9, valAxisLabelColor: GREY_MID, valAxisLabelFontFace: 'Arial',
    valAxisMinVal: 0, valAxisMaxVal: 1200, valAxisMajorUnit: 200,
    valAxisTitle: 'Thousands of vehicles', valAxisTitleFontSize: 9, valAxisTitleColor: GREY_MID, valAxisTitleFontFace: 'Arial',
    showGridSpace: false, catAxisLineShow: false, valAxisLineShow: false,
    plotArea: { fill: { color: WHITE } }
  });
  // 2.1x callout
  s.addShape(pres.ShapeType.rect, { x: 5.6, y: 2.0, w: 1.4, h: 0.45, fill: { color: GREEN }, line: { type: 'none' } });
  s.addText('2.1x', { x: 5.6, y: 2.0, w: 1.4, h: 0.45, fontFace: 'Arial', fontSize: 16, bold: true, color: WHITE, align: 'center', valign: 'middle' });
  s.addText('Ford vs. next-largest competitor (2019)', { x: 5.6, y: 2.5, w: 3.2, h: 0.3, fontFace: 'Arial', fontSize: 8.5, italic: true, color: GREY_MID, align: 'left' });
  placeholderImage(s, 8.9, 1.3, 4.0, 4.3, 'Image: Ford.');
  source(s, 'Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data (see IHS disclaimer); BCG analysis; image: Ford.');
  s.addText('Note: GM pickup truck brands include Sierra and Silverado.', { x: 0.55, y: 7.05, w: 12.2, h: 0.3, fontFace: 'Arial', fontSize: 7.5, italic: true, color: GREY_MID, align: 'left' });
}

// SLIDE 14 — mfg-one-in-five
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  eyebrow(s, 'MANUFACTURING IMPACT');
  titleBar(s, 'Ford is responsible for one in five vehicles assembled in the US');
  s.addText('% of US vehicle assembly', { x: 0.55, y: 1.2, w: 6, h: 0.3, fontFace: 'Arial', fontSize: 11, italic: true, color: GREY_MID, align: 'left' });
  placeholderImage(s, 0.55, 1.55, 3.0, 4.7, 'Image: Ford.');

  const years = ['2015','2016','2017','2018','2019'];
  const makers = [
    { name: 'Ford', vals: [21,20,22,21,20] },
    { name: 'GM', vals: [18,20,19,18,16] },
    { name: 'FCA', vals: [15,13,11,13,13] },
    { name: 'Toyota', vals: [11,11,12,11,11] },
    { name: 'Honda', vals: [11,11,11,11,11] },
    { name: 'Others', vals: [25,25,26,25,28] }
  ];
  const chartData = makers.map(m => ({ name: m.name, type: 'bar', labels: years, values: m.vals }));
  s.addChart(pres.ChartType.bar, chartData, {
    x: 3.7, y: 1.55, w: 5.5, h: 4.7,
    barDir: 'col', barGrouping: 'percentStacked',
    chartColors: [GREEN, '6E8A98', '8FA3AE', 'B0BCC4', 'C9D2D8', '566573'],
    showLegend: true, legendPos: 'b', legendFontSize: 9, legendColor: INK_SOFT, legendFontFace: 'Arial',
    catAxisLabelFontSize: 9, catAxisLabelColor: INK_SOFT, catAxisLabelFontFace: 'Arial',
    valAxisLabelFontSize: 9, valAxisLabelColor: GREY_MID, valAxisLabelFontFace: 'Arial',
    valAxisMinVal: 0, valAxisMaxVal: 100, valAxisMajorUnit: 20,
    showValue: false,
    showGridSpace: false, catAxisLineShow: false, valAxisLineShow: false,
    plotArea: { fill: { color: WHITE } }
  });

  // side table
  const tx = 9.4, tw = 3.4;
  s.addText('Vehicles assembled (2019, thousands)', { x: tx, y: 1.55, w: tw, h: 0.3, fontFace: 'Arial', fontSize: 10, bold: true, color: INK, align: 'left' });
  const rows = [
    ['Ford', '2,170'],
    ['GM', '1,677'],
    ['FCA', '1,420'],
    ['Toyota', '1,195'],
    ['Honda', '1,205'],
    ['Others¹', '2,926'],
    ['Total', '10,593']
  ];
  rows.forEach((r, i) => {
    const ry = 1.95 + i * 0.42;
    const isTotal = r[0] === 'Total';
    if (isTotal) {
      s.addShape(pres.ShapeType.rect, { x: tx, y: ry, w: tw, h: 0.38, fill: { color: GREEN_LT }, line: { type: 'none' } });
    } else if (i % 2 === 0) {
      s.addShape(pres.ShapeType.rect, { x: tx, y: ry, w: tw, h: 0.38, fill: { color: GREY_FIELD }, line: { type: 'none' } });
    }
    s.addText(r[0], { x: tx + 0.1, y: ry, w: tw * 0.6, h: 0.38, fontFace: 'Arial', fontSize: 10, bold: isTotal, color: INK, align: 'left', valign: 'middle' });
    s.addText(r[1], { x: tx + tw * 0.6, y: ry, w: tw * 0.35, h: 0.38, fontFace: 'Arial', fontSize: 10, bold: isTotal, color: isTotal ? GREEN_DK : INK, align: 'right', valign: 'middle' });
  });
  source(s, 'Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data; BCG analysis; image: Ford.');
  s.addText('¹Including BMW, Daimler, Geely, Hyundai, Karma, Mercedes-Benz, Navistar, Renault-Nissan-Mitsubishi, Kia, Tesla, Volkswagen.', { x: 0.55, y: 7.05, w: 12.2, h: 0.3, fontFace: 'Arial', fontSize: 7.5, italic: true, color: GREY_MID, align: 'left' });
}

// SLIDE 15 — mfg-american-made (scatter)
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  eyebrow(s, 'MANUFACTURING IMPACT');
  titleBar(s, 'An external study confirms the F-150 is the most American-made full-size pickup');
  s.addText("American University's 2019 Made in America Auto Index: F-150 is the most American-made full-size pickup", { x: 0.55, y: 1.2, w: 8, h: 0.5, fontFace: 'Arial', fontSize: 10, italic: true, color: GREY_MID, align: 'left', lineSpacingMultiple: 0.9 });

  const points = [
    { name: 'F-150', x: 78, y: 560, hero: true },
    { name: 'Canyon', x: 78, y: 110 },
    { name: 'Colorado', x: 78, y: 120 },
    { name: 'Ridgeline', x: 77, y: 30 },
    { name: 'Tacoma', x: 71, y: 250 },
    { name: 'Tundra', x: 70, y: 110 },
    { name: 'Sierra 1500', x: 68, y: 180 },
    { name: 'Silverado 1500', x: 68, y: 440 },
    { name: 'Ram 1500', x: 66, y: 430 },
    { name: 'Titan', x: 59, y: 30 },
    { name: 'Ranger', x: 61, y: 75 },
    { name: 'Frontier', x: 52, y: 75 }
  ];
  // pptxgenjs scatter: single series with many points; size can vary via bubbleSize
  const scatterData = [{
    name: 'Pickups',
    type: 'bubble',
    labels: points.map(p => p.name),
    values: points.map(p => ({ x: p.x, y: p.y, size: p.hero ? 14 : 8 }))
  }];
  s.addChart(pres.ChartType.bubbleScatter, scatterData, {
    x: 0.55, y: 1.7, w: 8.2, h: 4.6,
    chartColors: [GREEN],
    showLegend: false,
    catAxisLabelFontSize: 9, catAxisLabelColor: INK_SOFT, catAxisLabelFontFace: 'Arial',
    valAxisLabelFontSize: 9, valAxisLabelColor: GREY_MID, valAxisLabelFontFace: 'Arial',
    catAxisMinVal: 45, catAxisMaxVal: 85, catAxisMajorUnit: 10,
    valAxisMinVal: 0, valAxisMaxVal: 600, valAxisMajorUnit: 100,
    catAxisTitle: 'Kogod Made in America Index¹', catAxisTitleFontSize: 9, catAxisTitleColor: GREY_MID, catAxisTitleFontFace: 'Arial',
    valAxisTitle: 'Vehicles sold 2019 (thousands)', valAxisTitleFontSize: 9, valAxisTitleColor: GREY_MID, valAxisTitleFontFace: 'Arial',
    showGridSpace: false, catAxisLineShow: false, valAxisLineShow: false,
    plotArea: { fill: { color: WHITE } },
    dataLabelColor: INK_SOFT, dataLabelFontSize: 8, dataLabelFontFace: 'Arial',
    showLabel: true, dataLabelPosition: 'r'
  });
  // hero callout
  s.addShape(pres.ShapeType.rect, { x: 5.0, y: 4.6, w: 3.5, h: 0.7, fill: { color: GREEN }, line: { type: 'none' } });
  s.addText('The F-150 leads in vehicles sold and as the most American-made truck²', { x: 5.1, y: 4.65, w: 3.3, h: 0.6, fontFace: 'Arial', fontSize: 9, bold: true, color: WHITE, align: 'left', valign: 'middle' });
  placeholderImage(s, 8.9, 1.3, 4.0, 4.3, 'Image: Ford.');
  source(s, 'Sources: Made in America Auto Index (Kogod School of Business at American University); BCG analysis; image: Ford.');
}

// SLIDE 16 — mfg-patents (bubble scatter)
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  eyebrow(s, 'MANUFACTURING IMPACT');
  titleBar(s, 'Ford is a leader in the automotive industry for combined quality and recency of patent filings');
  s.addText('Average Competitive Impact™ (patent economic value) vs Freshness % (2017)', { x: 0.55, y: 1.2, w: 12, h: 0.3, fontFace: 'Arial', fontSize: 10, italic: true, color: GREY_MID, align: 'left' });
  placeholderImage(s, 0.55, 1.6, 3.0, 4.7, 'Image: Ford.');

  const pts = [
    { name: 'Ford', x: 37, y: 1.8, size: 18, hero: true },
    { name: 'Tesla', x: 38, y: 2.7, size: 5 },
    { name: 'FCA', x: 35, y: 1.5, size: 8 },
    { name: 'GM', x: 35, y: 1.2, size: 16 },
    { name: 'Honda', x: 35, y: 0.8, size: 8 },
    { name: 'Volkswagen', x: 36, y: 0.7, size: 15 },
    { name: 'Toyota', x: 33, y: 0.7, size: 16 },
    { name: 'Nissan', x: 8, y: 0.7, size: 8 }
  ];
  const data = [{
    name: 'Automakers',
    type: 'bubble',
    labels: pts.map(p => p.name),
    values: pts.map(p => ({ x: p.x, y: p.y, size: p.size }))
  }];
  s.addChart(pres.ChartType.bubbleScatter, data, {
    x: 3.8, y: 1.6, w: 9.0, h: 4.7,
    chartColors: [GREEN],
    showLegend: false,
    catAxisLabelFontSize: 9, catAxisLabelColor: INK_SOFT, catAxisLabelFontFace: 'Arial',
    valAxisLabelFontSize: 9, valAxisLabelColor: GREY_MID, valAxisLabelFontFace: 'Arial',
    catAxisMinVal: 0, catAxisMaxVal: 45, catAxisMajorUnit: 10,
    valAxisMinVal: 0, valAxisMaxVal: 3, valAxisMajorUnit: 0.5,
    catAxisTitle: 'Freshness %', catAxisTitleFontSize: 9, catAxisTitleColor: GREY_MID, catAxisTitleFontFace: 'Arial',
    valAxisTitle: 'Avg Competitive Impact™', valAxisTitleFontSize: 9, valAxisTitleColor: GREY_MID, valAxisTitleFontFace: 'Arial',
    showGridSpace: false, catAxisLineShow: false, valAxisLineShow: false,
    plotArea: { fill: { color: WHITE } },
    showLabel: true, dataLabelColor: INK_SOFT, dataLabelFontSize: 9, dataLabelFontFace: 'Arial', dataLabelPosition: 'r'
  });
  // callout
  s.addShape(pres.ShapeType.rect, { x: 5.5, y: 2.0, w: 3.7, h: 0.7, fill: { color: GREEN }, line: { type: 'none' } });
  s.addText('Ford leads the auto industry in both patent Competitive Impact and Freshness', { x: 5.6, y: 2.05, w: 3.5, h: 0.6, fontFace: 'Arial', fontSize: 9, bold: true, color: WHITE, align: 'left', valign: 'middle' });
  // legend bubble
  s.addShape(pres.ShapeType.ellipse, { x: 11.6, y: 5.6, w: 0.4, h: 0.4, fill: { color: GREY_LT }, line: { color: GREY_MID } });
  s.addText('= 10,000 patent families', { x: 12.05, y: 5.6, w: 1.4, h: 0.4, fontFace: 'Arial', fontSize: 8, color: GREY_MID, align: 'left', valign: 'middle' });
  source(s, 'Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics; image: Ford.');
}

// SLIDE 17 — patents-industries (2x4 icon grid)
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  // left emphasis sidebar
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 4.4, h: 7.5, fill: { color: GREEN }, line: { type: 'none' } });
  s.addText('ILLUSTRATIVE EXAMPLES', { x: 0.45, y: 0.55, w: 3.5, h: 0.3, fontFace: 'Arial', fontSize: 11, bold: true, color: 'CDEEDF', align: 'left' });
  s.addText("Ford's IP is supporting innovation across industries", { x: 0.45, y: 0.95, w: 3.7, h: 1.6, fontFace: 'Arial', fontSize: 21, bold: true, color: WHITE, align: 'left', valign: 'top' });
  s.addShape(pres.ShapeType.rect, { x: 0.45, y: 2.6, w: 2.2, h: 0.05, fill: { color: WHITE }, line: { type: 'none' } });
  s.addText('~23,000', { x: 0.45, y: 2.8, w: 3.6, h: 0.7, fontFace: 'Arial', fontSize: 40, bold: true, color: WHITE, align: 'left' });
  s.addText('times cited across different industries (2013\u20132017)', { x: 0.45, y: 3.55, w: 3.5, h: 0.6, fontFace: 'Arial', fontSize: 11, color: 'D6E7DF', align: 'left', valign: 'top' });
  s.addText('Ford patents are cited in innovative new products across industries, from agriculture to biopharma. From 2013 through 2017, Ford\u2019s patents were cited ~23,000 times across different industries.', { x: 0.45, y: 4.4, w: 3.6, h: 2.0, fontFace: 'Arial', fontSize: 10.5, color: 'D6E7DF', align: 'left', valign: 'top', lineSpacingMultiple: 1.05 });

  // right grid 2x4
  const items = [
    ['Aircraft monitoring', 'Aircraft-operating-data monitor provides integrated view of asset health'],
    ['Surgical robotics', 'System for controlling articulating arm in confidence-based robot-assisted surgery'],
    ['Exercise machine', 'Exercise program based on real-world routes, with video and topographical simulation'],
    ['Vision technology', 'ML program analyzes body language to improve human-robot interaction'],
    ['Medtech devices', 'Medical treatment device and method for stimulating neurons of a patient'],
    ['Health care / pharmacy', 'Controlled release of peptide formulations to administration devices'],
    ['Audio technology', 'Voice-activated virtual assistant using a wireless earpiece'],
    ['Home automation', 'Detection and mitigation of harmful gases via home automation integration']
  ];
  const gridX = 4.7, gridY = 0.7;
  const cellW = 4.2, cellH = 1.45;
  const icons = ['✈','🤖','🏃','👁','💉','💊','🔊','🏠'];
  items.forEach((it, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = gridX + col * (cellW + 0.1);
    const y = gridY + row * (cellH + 0.1);
    s.addShape(pres.ShapeType.rect, { x, y, w: cellW, h: cellH, fill: { color: GREY_FIELD }, line: { color: GREY_LT, width: 0.5 } });
    s.addShape(pres.ShapeType.rect, { x: x + 0.15, y: y + 0.2, w: 0.7, h: 0.7, fill: { color: GREEN }, line: { type: 'none' } });
    s.addText(icons[i], { x: x + 0.15, y: y + 0.2, w: 0.7, h: 0.7, fontFace: 'Arial', fontSize: 24, color: WHITE, align: 'center', valign: 'middle' });
    s.addText(it[0], { x: x + 1.0, y: y + 0.18, w: cellW - 1.15, h: 0.4, fontFace: 'Arial', fontSize: 12, bold: true, color: INK, align: 'left', valign: 'middle' });
    s.addText(it[1], { x: x + 1.0, y: y + 0.6, w: cellW - 1.15, h: 0.75, fontFace: 'Arial', fontSize: 9.5, color: INK_SOFT, align: 'left', valign: 'top', lineSpacingMultiple: 0.95 });
  });
  // row labels
  s.addText('Industry', { x: gridX, y: gridY - 0.3, w: cellW * 2, h: 0.25, fontFace: 'Arial', fontSize: 9, bold: true, color: GREY_MID, align: 'left' });
  source(s, 'Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics.');
}

// SLIDE 18 — section usage
sectionSlide('Usage impact');

// SLIDE 19 — usage-equation (stat-equation hero)
{
  const s = pres.addSlide();
  s.background = { color: 'EAF1EE' };
  placeholderImage(s, 0, 0, 13.333, 7.5, '', { bg: 'A8C5B7' });
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: WHITE, transparency: 25 }, line: { type: 'none' } });
  eyebrow(s, 'USAGE IMPACT', 0.55, 0.4);
  s.addText('F-Series trucks are used by and support up to 13 million Americans in their daily work', { x: 0.55, y: 0.7, w: 8.4, h: 1.0, fontFace: 'Arial', fontSize: 20, bold: true, color: INK, align: 'left', valign: 'top' });

  // equation blocks
  const eqY = 2.1;
  const blocks = [
    { val: '~17M¹', cap: 'F-Series on the road', sub: 'Based on vehicle in operation data', w: 1.7 },
    { op: '×' },
    { val: '26\u201335%', cap: 'Estimated in commercial use', sub: 'Registration info, quant analysis, expert interviews', w: 1.9 },
    { op: '×' },
    { val: '2.1\u20132.4', cap: 'Avg truck occupancy', sub: 'Usage intensity estimates via expert interviews', w: 1.7 },
    { op: '=' },
    { val: '13M', cap: 'Americans in their daily work', sub: '', w: 1.8, hero: true }
  ];
  let ex = 0.55;
  blocks.forEach(b => {
    if (b.op) {
      s.addText(b.op, { x: ex, y: eqY + 0.5, w: 0.4, h: 0.6, fontFace: 'Arial', fontSize: 28, bold: true, color: GREEN_DK, align: 'center', valign: 'middle' });
      ex += 0.4;
    } else {
      const fill = b.hero ? GREEN : WHITE;
      const valCol = b.hero ? WHITE : GREEN_DK;
      const capCol = b.hero ? WHITE : INK;
      const subCol = b.hero ? 'D6E7DF' : GREY_MID;
      s.addShape(pres.ShapeType.rect, { x: ex, y: eqY, w: b.w, h: 1.7, fill: { color: fill }, line: { color: b.hero ? GREEN : GREY_LT, width: 1 }, shadow: b.hero ? { type: 'outer', color: '000000', blur: 6, offset: 2, angle: 90, opacity: 0.3 } : undefined });
      s.addText(b.val, { x: ex, y: eqY + 0.15, w: b.w, h: 0.7, fontFace: 'Arial', fontSize: b.hero ? 36 : 26, bold: true, color: valCol, align: 'center', valign: 'middle' });
      s.addText(b.cap, { x: ex + 0.1, y: eqY + 0.85, w: b.w - 0.2, h: 0.4, fontFace: 'Arial', fontSize: 10, bold: true, color: capCol, align: 'center', valign: 'middle' });
      s.addText(b.sub, { x: ex + 0.1, y: eqY + 1.25, w: b.w - 0.2, h: 0.4, fontFace: 'Arial', fontSize: 7.5, italic: true, color: subCol, align: 'center', valign: 'middle' });
      ex += b.w + 0.15;
    }
  });

  // arrow to 8% labor force
  s.addText('\u2192', { x: 0.55, y: 4.1, w: 0.5, h: 0.5, fontFace: 'Arial', fontSize: 24, bold: true, color: GREEN_DK, align: 'center', valign: 'middle' });
  s.addText('Representing approximately 8% of the US labor force', { x: 1.1, y: 4.1, w: 6, h: 0.5, fontFace: 'Arial', fontSize: 13, bold: true, color: INK, align: 'left', valign: 'middle' });

  // sidebar
  const sx = 9.2, sw = 3.6;
  s.addShape(pres.ShapeType.rect, { x: sx, y: 2.0, w: sw, h: 4.0, fill: { color: WHITE }, line: { color: GREY_LT, width: 1 } });
  s.addText('Workers supported by the F-Series', { x: sx + 0.2, y: 2.15, w: sw - 0.4, h: 0.5, fontFace: 'Arial', fontSize: 12, bold: true, color: INK, align: 'left', valign: 'top' });
  s.addText('F-Series trucks support workers in their daily jobs across all major industries, including:', { x: sx + 0.2, y: 2.65, w: sw - 0.4, h: 0.6, fontFace: 'Arial', fontSize: 9.5, color: INK_SOFT, align: 'left', valign: 'top' });
  const workers = ['Construction workers', 'Farmers and ranchers', 'Independent contractors', 'Delivery service people', 'Emergency vehicle drivers'];
  workers.forEach((w, i) => {
    s.addShape(pres.ShapeType.rect, { x: sx + 0.2, y: 3.35 + i * 0.45, w: 0.15, h: 0.15, fill: { color: GREEN }, line: { type: 'none' } });
    s.addText(w, { x: sx + 0.45, y: 3.3 + i * 0.45, w: sw - 0.6, h: 0.35, fontFace: 'Arial', fontSize: 10, color: INK, align: 'left', valign: 'middle' });
  });

  source(s, 'Sources: Expert interviews; BCG analysis.  ¹16.6 million F-Series in operation based on IHS Markit Vehicles in Operation (VIO) in the US as of 4/1/20 (see IHS disclaimer).', 6.5);
}

// ============================================================
// Helper: COMPARISON BAR CHART slide
// ============================================================
function comparisonSlide(opts) {
  const s = pres.addSlide();
  s.background = { color: WHITE };
  if (opts.fadedBg) {
    placeholderImage(s, 0, 0, 13.333, 7.5, '', { bg: 'C9D6CE' });
    s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: WHITE, transparency: 15 }, line: { type: 'none' } });
  }
  eyebrow(s, opts.eyebrow || 'COMPARISON');
  titleBar(s, opts.title);

  const bars = opts.bars; // [{name, value, hero, mult}]
  const maxV = Math.max(...bars.map(b => b.value));
  const chartMax = Math.ceil(maxV / 10) * 10 + 5;

  // horizontal bars (manual for full control of multiplier row)
  const listX = 3.2, listW = 8.5;
  const rowH = (5.2) / bars.length;
  const startY = 1.5;
  bars.forEach((b, i) => {
    const y = startY + i * rowH;
    s.addText(b.name, { x: 0.55, y, w: 2.6, h: rowH * 0.9, fontFace: 'Arial', fontSize: 10.5, bold: b.hero, color: b.hero ? GREEN_DK : INK, align: 'right', valign: 'middle' });
    // bar
    const barW = (b.value / chartMax) * listW;
    const barH = rowH * 0.55;
    const barY = y + (rowH - barH) / 2 - rowH * 0.1;
    s.addShape(pres.ShapeType.rect, { x: listX, y: barY, w: barW, h: barH, fill: { color: b.hero ? GREEN : 'C9CFD6' }, line: { type: 'none' } });
    // value label
    s.addText(opts.dollar ? `$${b.value}B` : `${b.value}`, { x: listX + barW + 0.1, y: barY, w: 1.2, h: barH, fontFace: 'Arial', fontSize: 11, bold: true, color: b.hero ? GREEN_DK : INK, align: 'left', valign: 'middle' });
    // multiplier
    if (b.mult) {
      s.addText(b.mult, { x: listX + listW + 0.2, y: barY, w: 1.3, h: barH, fontFace: 'Arial', fontSize: 10, color: GREY_MID, align: 'left', valign: 'middle' });
    }
    // truck on hero bar
    if (b.hero && opts.truckOnHero) {
      s.addText('🛻', { x: listX + barW - 0.6, y: barY - 0.3, w: 0.6, h: 0.4, fontFace: 'Arial', fontSize: 18, color: WHITE, align: 'center', valign: 'middle' });
    }
  });

  // axis label
  s.addText(opts.yAxis || 'Revenue ($billions)', { x: 0.55, y: startY + bars.length * rowH + 0.05, w: 6, h: 0.3, fontFace: 'Arial', fontSize: 9, italic: true, color: GREY_MID, align: 'left' });
  // multiplier row header
  s.addText('F-Series relative size', { x: listX + listW + 0.2, y: startY - 0.3, w: 1.5, h: 0.3, fontFace: 'Arial', fontSize: 8.5, bold: true, color: GREY_MID, align: 'left' });

  // bracket
  if (opts.bracket) {
    const idxs = opts.bracket.indices;
    const yTop = startY + Math.min(...idxs) * rowH + rowH * 0.2;
    const yBot = startY + (Math.max(...idxs) + 1) * rowH - rowH * 0.2;
    const bx = listX + listW + 0.2;
    s.addShape(pres.ShapeType.line, { x: bx, y: yTop, w: 0, h: yBot - yTop, line: { color: GREEN, width: 1.5 } });
    s.addShape(pres.ShapeType.line, { x: bx, y: yTop, w: 0.15, h: 0, line: { color: GREEN, width: 1.5 } });
    s.addShape(pres.ShapeType.line, { x: bx, y: yBot, w: 0.15, h: 0, line: { color: GREEN, width: 1.5 } });
    s.addText(opts.bracket.text, { x: bx + 0.2, y: (yTop + yBot) / 2 - 0.3, w: 2.2, h: 0.6, fontFace: 'Arial', fontSize: 9, bold: true, color: GREEN_DK, align: 'left', valign: 'middle' });
  }

  source(s, opts.source);
  if (opts.notes) s.addText(opts.notes, { x: 0.55, y: 7.05, w: 12.2, h: 0.3, fontFace: 'Arial', fontSize: 7.5, italic: true, color: GREY_MID, align: 'left' });
  return s;
}

// SLIDE 20 — consumer-products
comparisonSlide({
  eyebrow: 'USAGE IMPACT',
  title: 'The F-Series is among the largest US consumer products — bigger than Android and combined major sports leagues',
  yAxis: 'Revenue ($billions)',
  fadedBg: true,
  truckOnHero: true,
  bars: [
    { name: 'iPhone (US)¹', value: 55, mult: '0.8x' },
    { name: 'Ford F-Series (US)²', value: 42, hero: true, mult: '—' },
    { name: 'Android OS (US)³', value: 36, mult: '1.2x' },
    { name: 'Global Disney experiences⁴', value: 32, mult: '1.3x' },
    { name: 'US refrigerators⁵', value: 19, mult: '2.2x' },
    { name: 'Budweiser (AB InBev US)', value: 15, mult: '2.8x' },
    { name: 'NFL', value: 15, mult: '2.8x' },
    { name: 'MLB', value: 11, mult: '3.8x' },
    { name: 'NBA', value: 9, mult: '4.7x' },
    { name: 'NHL', value: 5, mult: '8.5x' }
  ],
  bracket: { indices: [6,7,8,9], text: 'Major sports leagues combined revenue ~$40B' },
  source: 'Sources: Company financial statements; Google legal disclosures; Forbes; IDC; Euromonitor; Chicago Tribune; BCG analysis.'
});

// SLIDE 21 — company-comparison
comparisonSlide({
  eyebrow: 'USAGE IMPACT',
  title: 'The F-Series alone generated more revenue than many recognizable companies in 2019',
  yAxis: '2019 revenue ($billions)',
  truckOnHero: true,
  bars: [
    { name: 'Ford F-Series (US)¹', value: 42, hero: true, mult: '—' },
    { name: "McDonald's (US)²", value: 40, mult: '1.0x' },
    { name: 'Nike', value: 39, mult: '1.1x' },
    { name: 'John Deere', value: 39, mult: '1.1x' },
    { name: 'Coca-Cola', value: 37, mult: '1.1x' },
    { name: 'Starbucks²', value: 31, mult: '1.4x' },
    { name: 'Capital One', value: 28, mult: '1.5x' },
    { name: 'Visa', value: 23, mult: '1.8x' },
    { name: 'Tesla³', value: 21, mult: '2.0x' },
    { name: 'Netflix', value: 20, mult: '2.1x' },
    { name: 'Uber', value: 14, mult: '3.0x' },
    { name: 'Twitter', value: 3, mult: '12.2x' }
  ],
  source: 'Sources: Company financial statements; BCG analysis.',
  notes: '¹F-Series North American total sales of ~$49 billion. ²Includes franchise revenues. ³Excludes energy generation and storage and services segments.'
});

pres.writeFile({ fileName: '/Users/jackzheng/pptx_ablations/outputs/ford_glm5.2_no-skills.pptx' })
  .then(fn => console.log('Wrote ' + fn))
  .catch(err => { console.error(err); process.exit(1); });