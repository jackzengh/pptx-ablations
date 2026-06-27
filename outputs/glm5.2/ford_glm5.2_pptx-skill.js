const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.author = "BCG";
pres.title = "The Economic Impact of Ford and the F-Series";

// ---------- Palette ----------
const C = {
  GREEN: "2E9E7B",
  GREEN_DARK: "1F7A5C",
  GREEN_DEEP: "176044",
  GREEN_LIGHT: "D4EDE3",
  GREEN_ACCENT: "38C172",
  INK: "1F2A37",
  INK_SOFT: "3B4A5A",
  GREY_LIGHT: "F1F2F4",
  GREY_FIELD: "E9EBEF",
  GREY_MID: "8A94A6",
  GREY_BAR: "C9CDD4",
  GREY_DARK: "5A6573",
  WHITE: "FFFFFF",
  IMG: "4A5A6A",
  IMG_DARK: "2E3A47",
  IMG_GREEN: "27463B",
};

const F_HEAD = "Georgia";
const F_BODY = "Calibri";

const SW = 10, SH = 5.625;

// ---------- Helpers ----------
function eyebrow(slide, text, x, y, color) {
  slide.addText(text, {
    x, y, w: 6, h: 0.28,
    fontFace: F_BODY, fontSize: 10.5, bold: true, color: color || C.GREEN_DARK,
    charSpacing: 2, margin: 0
  });
}

function titleBox(slide, text, x, y, w, color, size) {
  slide.addText(text, {
    x, y, w, h: 1.0,
    fontFace: F_HEAD, fontSize: size || 22, bold: true, color: color || C.INK,
    align: "left", valign: "top", margin: 0, lineSpacingMultiple: 0.98
  });
}

function sourceNote(slide, text, x, y, w) {
  slide.addText(text, {
    x, y, w, h: 0.5,
    fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, italic: true,
    align: "left", valign: "top", margin: 0, lineSpacingMultiple: 0.95
  });
}

function imagePlaceholder(slide, x, y, w, h, label, dark) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: dark ? C.IMG_DARK : C.IMG },
    line: { color: C.IMG_DARK, width: 0 }
  });
  // subtle diagonal accent
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y: y + h - 0.28, w: w, h: 0.28,
    fill: { color: C.IMG_DARK }
  });
  if (label) {
    slide.addText(label, {
      x: x + 0.12, y: y + h - 0.3, w: w - 0.24, h: 0.24,
      fontFace: F_BODY, fontSize: 8, color: "D6DCE2", italic: true, margin: 0, valign: "middle"
    });
  }
}

function fadedImageBlock(slide, x, y, w, h, baseColor, label) {
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: baseColor } });
  // faux fade: lighter overlay bands
  slide.addShape(pres.shapes.RECTANGLE, { x, y, w: w, h: h, fill: { color: C.WHITE, transparency: 78 } });
  if (label) {
    slide.addText(label, {
      x: x + 0.12, y: y + h - 0.28, w: w - 0.24, h: 0.22,
      fontFace: F_BODY, fontSize: 7.5, color: "5A6573", italic: true, margin: 0, valign: "middle"
    });
  }
}

function sectionNav(slide, active) {
  const sections = ["Employment impact", "GDP impact", "Manufacturing impact", "Usage impact"];
  slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.5, h: SH, fill: { color: C.GREEN } });
  // brand mark
  slide.addText("FORD  |  BCG", {
    x: 0.5, y: 0.45, w: 2.8, h: 0.3,
    fontFace: F_BODY, fontSize: 11, bold: true, color: C.WHITE, charSpacing: 3, margin: 0
  });
  // section title small
  slide.addText("CONTENTS", {
    x: 0.5, y: 1.25, w: 2.8, h: 0.3,
    fontFace: F_BODY, fontSize: 10, bold: true, color: "BFE3D4", charSpacing: 3, margin: 0
  });
  sections.forEach((s, i) => {
    const yy = 1.65 + i * 0.62;
    const isActive = s === active;
    if (isActive) {
      slide.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: yy, w: 0.06, h: 0.34, fill: { color: C.WHITE } });
    }
    slide.addText(s, {
      x: 0.68, y: yy - 0.02, w: 2.6, h: 0.4,
      fontFace: F_BODY, fontSize: 14, bold: isActive, color: isActive ? C.WHITE : "A9D4C2", margin: 0, valign: "middle"
    });
  });
  slide.addText("The Economic Impact of\nFord and the F-Series", {
    x: 0.5, y: SH - 1.1, w: 2.8, h: 0.8,
    fontFace: F_HEAD, fontSize: 11, color: "CDEBE0", italic: true, margin: 0, lineSpacingMultiple: 0.95
  });
}

// Waterfall renderer
function drawWaterfall(slide, ox, oy, ow, oh, steps, yMax, unit, valueFmt) {
  const padL = 0.45, padR = 0.2, padB = 0.95, padT = 0.55;
  const plotW = ow - padL - padR;
  const plotH = oh - padB - padT;
  const n = steps.length;
  const barGap = 0.1;
  const barW = (plotW - barGap * (n - 1)) / n;
  const scale = plotH / yMax;

  // y axis
  slide.addShape(pres.shapes.LINE, { x: ox + padL, y: oy + padT, w: 0, h: plotH, line: { color: C.GREY_MID, width: 0.75 } });
  slide.addShape(pres.shapes.LINE, { x: ox + padL, y: oy + padT + plotH, w: plotW, h: 0, line: { color: C.GREY_DARK, width: 1 } });

  // gridlines + y labels
  const ticks = 5;
  for (let i = 0; i <= ticks; i++) {
    const v = (yMax / ticks) * i;
    const gy = oy + padT + plotH - v * scale;
    if (i > 0) {
      slide.addShape(pres.shapes.LINE, { x: ox + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    }
    slide.addText(unit === "k" ? Math.round(v) + "" : v.toFixed(0), {
      x: ox + padL - 0.42, y: gy - 0.1, w: 0.38, h: 0.2,
      fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "right", margin: 0, valign: "middle"
    });
  }

  let cum = 0;
  const data = steps.map(s => {
    if (s.total) { return { ...s, base: 0, top: s.mid }; }
    const base = cum;
    const top = cum + s.mid;
    cum = top;
    return { ...s, base, top };
  });

  data.forEach((d, i) => {
    const bx = ox + padL + i * (barW + barGap);
    const barH = (d.top - d.base) * scale;
    const by = oy + padT + plotH - d.top * scale;
    const color = d.total ? C.INK : (d.dark ? C.GREEN_DARK : C.GREEN);
    slide.addShape(pres.shapes.RECTANGLE, { x: bx, y: by, w: barW, h: barH, fill: { color } });
    // connector
    if (i < n - 1 && !data[i + 1].total && !d.total) {
      slide.addShape(pres.shapes.LINE, { x: bx + barW, y: by, w: barGap, h: 0, line: { color: C.GREY_MID, width: 0.75, dashType: "dash" } });
    }
    // value label
    slide.addText(valueFmt ? valueFmt(d) : ("~" + d.mid), {
      x: bx - 0.08, y: by - 0.26, w: barW + 0.16, h: 0.22,
      fontFace: F_BODY, fontSize: 9.5, bold: true, color: C.INK, align: "center", margin: 0
    });
    // category label
    slide.addText(d.label, {
      x: bx - 0.12, y: oy + padT + plotH + 0.06, w: barW + 0.24, h: 0.55,
      fontFace: F_BODY, fontSize: 8, color: C.INK_SOFT, align: "center", valign: "top", margin: 0, lineSpacingMultiple: 0.92
    });
  });

  return { plotX: ox + padL, plotY: oy + padT, plotW, plotH, barW, barGap, scale, data };
}

function bracket(slide, x1, x2, y, label, color) {
  slide.addShape(pres.shapes.LINE, { x: x1, y, w: x2 - x1, h: 0, line: { color: color || C.GREEN_DARK, width: 1.25 } });
  slide.addShape(pres.shapes.LINE, { x: x1, y: y - 0.05, w: 0, h: 0.1, line: { color: color || C.GREEN_DARK, width: 1.25 } });
  slide.addShape(pres.shapes.LINE, { x: x2, y: y - 0.05, w: 0, h: 0.1, line: { color: color || C.GREEN_DARK, width: 1.25 } });
  slide.addText(label, {
    x: x1, y: y - 0.3, w: x2 - x1, h: 0.26,
    fontFace: F_BODY, fontSize: 8.5, bold: true, color: color || C.GREEN_DARK, align: "center", margin: 0
  });
}

// ============================================================
// SLIDE 1 — COVER
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  // green sidebar left third
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.5, h: SH, fill: { color: C.GREEN } });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.5, y: 0, w: 0.06, h: SH, fill: { color: C.GREEN_DEEP } });
  // hero image right
  imagePlaceholder(s, 3.56, 0, 6.44, SH, "Image: Ford", true);
  // faux truck silhouette accent
  s.addShape(pres.shapes.RECTANGLE, { x: 3.56, y: SH - 1.2, w: 6.44, h: 1.2, fill: { color: C.IMG_DARK } });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.56, y: SH - 1.23, w: 6.44, h: 0.04, fill: { color: C.GREEN } });

  // sidebar content
  s.addText("BCG  |  Ford", {
    x: 0.5, y: 0.5, w: 2.7, h: 0.3, fontFace: F_BODY, fontSize: 11, bold: true, color: C.WHITE, charSpacing: 3, margin: 0
  });
  s.addText("SEPTEMBER 2020", {
    x: 0.5, y: 0.95, w: 2.7, h: 0.3, fontFace: F_BODY, fontSize: 10, color: "CDEBE0", charSpacing: 3, margin: 0
  });

  s.addText("The Economic\nImpact of Ford\nand the F-Series", {
    x: 0.5, y: 1.9, w: 2.8, h: 2.4, fontFace: F_HEAD, fontSize: 30, bold: true, color: C.WHITE,
    margin: 0, lineSpacingMultiple: 1.02, valign: "top"
  });

  s.addText("An assessment of the importance of the F-Series\nand Ford to the US economy.", {
    x: 0.5, y: SH - 1.4, w: 2.8, h: 0.8, fontFace: F_BODY, fontSize: 10.5, color: "CDEBE0", italic: true, margin: 0, lineSpacingMultiple: 0.95
  });
}

// ============================================================
// SLIDE 2 — CONTEXT
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  // green sidebar left with faded landscape
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.7, h: SH, fill: { color: C.GREEN } });
  fadedImageBlock(s, 0, 0, 3.7, SH, C.IMG_GREEN, null);
  s.addShape(pres.shapes.RECTANGLE, { x: 3.7, y: 0, w: 0.05, h: SH, fill: { color: C.GREEN_DEEP } });

  // right large landscape image
  imagePlaceholder(s, 3.75, 0, 6.25, SH, "Image: Ford", true);

  // sidebar content
  eyebrow(s, "CONTEXT", 0.5, 0.55, C.WHITE);
  titleBox(s, "Context for this document", 0.5, 0.9, 3.0, C.WHITE, 20);

  s.addText("Summary of the study", {
    x: 0.5, y: 2.05, w: 3.0, h: 0.3, fontFace: F_HEAD, fontSize: 12, bold: true, color: C.WHITE, margin: 0
  });
  s.addText("BCG evaluated the importance of the F-Series and Ford to the US economy through the lenses of employment, GDP, and manufacturing impact, as well as through comparisons to other US products and companies.", {
    x: 0.5, y: 2.4, w: 3.0, h: 1.3, fontFace: F_BODY, fontSize: 9.5, color: C.WHITE, margin: 0, lineSpacingMultiple: 0.95
  });

  s.addText("Approach", {
    x: 0.5, y: 3.75, w: 3.0, h: 0.3, fontFace: F_HEAD, fontSize: 12, bold: true, color: C.WHITE, margin: 0
  });
  s.addText("BCG evaluated the impact of the F-Series and Ford across four dimensions:", {
    x: 0.5, y: 4.05, w: 3.0, h: 0.45, fontFace: F_BODY, fontSize: 9.5, color: C.WHITE, margin: 0, lineSpacingMultiple: 0.95
  });

  // image overlay: approach list on the image area bottom
  const items = [
    "1.  Employment impact at a national and select regional levels",
    "2.  Economic impact at a national and select regional levels",
    "3.  Ford's current and historical US manufacturing presence",
    "4.  Product usage illustrating how the F-Series and Ford support Americans"
  ];
  s.addShape(pres.shapes.RECTANGLE, { x: 3.75, y: 3.5, w: 6.25, h: 2.125, fill: { color: C.WHITE } });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.75, y: 3.5, w: 6.25, h: 0.06, fill: { color: C.GREEN } });
  s.addText("FOUR DIMENSIONS OF IMPACT", {
    x: 4.05, y: 3.62, w: 5.8, h: 0.3, fontFace: F_BODY, fontSize: 10, bold: true, color: C.GREEN_DARK, charSpacing: 2, margin: 0
  });
  items.forEach((t, i) => {
    s.addText(t, {
      x: 4.05, y: 4.0 + i * 0.4, w: 5.8, h: 0.38,
      fontFace: F_BODY, fontSize: 11, color: C.INK, margin: 0, valign: "middle"
    });
  });

  sourceNote(s, "Source: BCG analysis.", 0.5, SH - 0.35, 3.0);
}

// ============================================================
// SLIDE 3 — KEY FINDINGS
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.GREY_LIGHT };
  // emphasis sidebar
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.5, h: SH, fill: { color: C.GREEN } });
  fadedImageBlock(s, 0, 0, 3.5, SH, C.IMG_GREEN, null);
  s.addShape(pres.shapes.RECTANGLE, { x: 3.5, y: 0, w: 0.05, h: SH, fill: { color: C.GREEN_DEEP } });

  eyebrow(s, "KEY FINDINGS", 0.5, 0.5, C.WHITE);
  titleBox(s, "Our study has uncovered several key economic and employment impacts of Ford and its F-Series production", 0.5, 0.85, 2.9, C.WHITE, 17);

  // right field
  s.addShape(pres.shapes.RECTANGLE, { x: 3.55, y: 0, w: 6.45, h: SH, fill: { color: C.WHITE } });

  const rows = [
    {
      label: "Economic and employment impact",
      active: true,
      points: [
        { stat: "13–14", txt: "US jobs supported for each direct Ford F-Series employee¹" },
        { stat: "~500,000", txt: "total jobs attributable to the F-Series" },
        { stat: "~$49B", txt: "contributed to US GDP, including multiplier effects²" },
        { stat: "13M", txt: "Americans supported in their daily work by F-Series trucks" }
      ]
    },
    { label: "Manufacturing impact", active: false, note: "Detail on later slides" },
    { label: "Usage impact", active: false, note: "Detail on later slides" }
  ];

  let yy = 0.55;
  rows.forEach((r, i) => {
    // icon square
    const sqColor = r.active ? C.GREEN : C.GREY_BAR;
    s.addShape(pres.shapes.RECTANGLE, { x: 3.85, y: yy, w: 0.5, h: 0.5, fill: { color: sqColor } });
    s.addText(String(i + 1), { x: 3.85, y: yy, w: 0.5, h: 0.5, fontFace: F_HEAD, fontSize: 18, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
    s.addText(r.label, {
      x: 4.5, y: yy - 0.02, w: 5.2, h: 0.3, fontFace: F_HEAD, fontSize: 13, bold: true, color: r.active ? C.INK : C.GREY_DARK, margin: 0, valign: "middle"
    });

    if (r.active) {
      let py = yy + 0.42;
      r.points.forEach(p => {
        s.addText(p.stat, {
          x: 4.5, y: py, w: 1.45, h: 0.28, fontFace: F_HEAD, fontSize: 15, bold: true, color: C.GREEN_DARK, margin: 0, valign: "middle"
        });
        s.addText(p.txt, {
          x: 5.97, y: py, w: 3.9, h: 0.28, fontFace: F_BODY, fontSize: 10, color: C.INK_SOFT, margin: 0, valign: "middle"
        });
        py += 0.34;
      });
      yy = py + 0.28;
    } else {
      s.addText(r.note, {
        x: 4.5, y: yy + 0.32, w: 5.2, h: 0.25, fontFace: F_BODY, fontSize: 9.5, color: C.GREY_MID, italic: true, margin: 0
      });
      yy += 0.85;
    }
    // vertical rule between rows
    if (i < rows.length - 1) {
      s.addShape(pres.shapes.LINE, { x: 3.85, y: yy - 0.08, w: 5.85, h: 0, line: { color: "E6E8EC", width: 1 } });
    }
  });

  // vertical rule down the column (decorative)
  s.addShape(pres.shapes.LINE, { x: 3.78, y: 0.55, w: 0, h: SH - 1.2, line: { color: C.GREEN_LIGHT, width: 1 } });

  // footnotes
  let fy = SH - 0.78;
  sourceNote(s, "Source: BCG analysis.", 3.85, fy, 5.9);
  sourceNote(s, "¹Includes dealership employment and impact on local communities.", 3.85, fy + 0.16, 5.9);
  sourceNote(s, "²Multiplier effects include after-sales services and community GDP impact driven by employee respending.", 3.85, fy + 0.32, 5.9);
}

// ============================================================
// SLIDE 4 — SUMMARY MFG & USAGE
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.GREY_LIGHT };
  eyebrow(s, "SUMMARY", 0.5, 0.45);
  titleBox(s, "Manufacturing leadership and unmatched usage reinforce the F-Series' impact", 0.5, 0.75, 9.0, C.INK, 20);

  // two columns
  const colW = 4.55, gap = 0.3;
  const col1x = 0.5, col2x = 0.5 + colW + gap;
  const colY = 1.7;

  function colBlock(x, label, iconLetter, points, color) {
    s.addShape(pres.shapes.RECTANGLE, { x, y: colY, w: 0.55, h: 0.55, fill: { color } });
    s.addText(iconLetter, { x, y: colY, w: 0.55, h: 0.55, fontFace: F_HEAD, fontSize: 22, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
    s.addText(label, { x: x + 0.68, y: colY - 0.02, w: colW - 0.7, h: 0.55, fontFace: F_HEAD, fontSize: 14, bold: true, color: C.INK, margin: 0, valign: "middle" });
    // underline
    s.addShape(pres.shapes.LINE, { x, y: colY + 0.66, w: colW, h: 0, line: { color: "D6D9DE", width: 1 } });
    points.forEach((p, i) => {
      s.addShape(pres.shapes.OVAL, { x: x + 0.04, y: colY + 0.84 + i * 0.62 + 0.1, w: 0.12, h: 0.12, fill: { color } });
      s.addText(p, {
        x: x + 0.26, y: colY + 0.8 + i * 0.62, w: colW - 0.3, h: 0.58,
        fontFace: F_BODY, fontSize: 10.5, color: C.INK_SOFT, margin: 0, valign: "top", lineSpacingMultiple: 0.95
      });
    });
  }

  // highlight helper for inline bold — use rich text
  function rich(parts, x, y, w, h) {
    s.addText(parts, { x, y, w, h, fontFace: F_BODY, fontSize: 10.5, color: C.INK_SOFT, margin: 0, valign: "top", lineSpacingMultiple: 0.95 });
  }

  // Column 1
  s.addShape(pres.shapes.RECTANGLE, { x: col1x, y: colY, w: 0.55, h: 0.55, fill: { color: C.GREEN } });
  s.addText("M", { x: col1x, y: colY, w: 0.55, h: 0.55, fontFace: F_HEAD, fontSize: 22, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
  s.addText("Manufacturing impact", { x: col1x + 0.68, y: colY - 0.02, w: colW - 0.7, h: 0.55, fontFace: F_HEAD, fontSize: 14, bold: true, color: C.INK, margin: 0, valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: col1x, y: colY + 0.66, w: colW, h: 0, line: { color: "D6D9DE", width: 1 } });
  const mfg = [
    [{text:"Ford assembled "},{text:"2x",options:{bold:true,color:C.GREEN_DARK}},{text:" as many full-size pickups "},{text:"in the US",options:{bold:true}},{text:" as any competitor in 2019"}],
    [{text:"Ford is the leading US auto manufacturer — responsible for "},{text:"one in five",options:{bold:true,color:C.GREEN_DARK}},{text:" vehicles assembled "},{text:"domestically",options:{bold:true}}],
    [{text:"Ford is a "},{text:"leader",options:{bold:true,color:C.GREEN_DARK}},{text:" in automotive innovation in terms of "},{text:"patent quality",options:{bold:true}},{text:" and "},{text:"recency",options:{bold:true}}],
    [{text:"The F-150 is the "},{text:"most American-made",options:{bold:true,color:C.GREEN_DARK}},{text:" full-size pickup truck (based on an external study)"}]
  ];
  mfg.forEach((p, i) => {
    s.addShape(pres.shapes.OVAL, { x: col1x + 0.04, y: colY + 0.86 + i * 0.7 + 0.08, w: 0.1, h: 0.1, fill: { color: C.GREEN } });
    rich(p, col1x + 0.26, colY + 0.82 + i * 0.7, colW - 0.3, 0.66);
  });

  // vertical rule
  s.addShape(pres.shapes.LINE, { x: col1x + colW + gap / 2, y: colY, w: 0, h: 3.4, line: { color: "D6D9DE", width: 1 } });

  // Column 2
  const uColor = C.GREEN_DARK;
  s.addShape(pres.shapes.RECTANGLE, { x: col2x, y: colY, w: 0.55, h: 0.55, fill: { color: uColor } });
  s.addText("U", { x: col2x, y: colY, w: 0.55, h: 0.55, fontFace: F_HEAD, fontSize: 22, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
  s.addText("Usage impact", { x: col2x + 0.68, y: colY - 0.02, w: colW - 0.7, h: 0.55, fontFace: F_HEAD, fontSize: 14, bold: true, color: C.INK, margin: 0, valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: col2x, y: colY + 0.66, w: colW, h: 0, line: { color: "D6D9DE", width: 1 } });
  const usage = [
    [{text:"The F-Series is "},{text:"among the most valuable consumer products",options:{bold:true,color:uColor}},{text:" in the US"}],
    [{text:"The F-Series is the "},{text:"most popular vehicle",options:{bold:true,color:uColor}},{text:" on the road in the US today…"}],
    [{text:"…and the F-Series is the "},{text:"highest-selling",options:{bold:true,color:uColor}},{text:" vehicle in the US over the last "},{text:"ten years",options:{bold:true}}],
    [{text:"The F-Series is the "},{text:"best-selling pickup",options:{bold:true,color:uColor}},{text:" truck in the world over the last "},{text:"ten years",options:{bold:true}}],
    [{text:"The F-150 is the most popular vehicle on the road in "},{text:"39 of 50 US",options:{bold:true,color:uColor}},{text:" states"}],
    [{text:"Ford is the "},{text:"most popular",options:{bold:true,color:uColor}},{text:" pickup truck in "},{text:"75%",options:{bold:true}},{text:" of commercial vocations"}]
  ];
  usage.forEach((p, i) => {
    s.addShape(pres.shapes.OVAL, { x: col2x + 0.04, y: colY + 0.86 + i * 0.48 + 0.07, w: 0.1, h: 0.1, fill: { color: uColor } });
    rich(p, col2x + 0.26, colY + 0.82 + i * 0.48, colW - 0.3, 0.46);
  });

  sourceNote(s, "Source: BCG analysis.", 0.5, SH - 0.35, 9.0);
}

// ============================================================
// SLIDE 5 — CONTENTS
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.GREEN };
  eyebrow(s, "CONTENTS", 0.5, 0.5, C.WHITE);
  titleBox(s, "Contents of this report", 0.5, 0.85, 9.0, C.WHITE, 24);

  const tiles = [
    { n: "1", t: "Employment impact", sub: "F-Series ~500,000 jobs; Ford ~1M jobs" },
    { n: "2", t: "GDP impact", sub: "F-Series ~$49B; Ford ~$100B" },
    { n: "3", t: "Manufacturing impact", sub: "Production, patents, American-made" },
    { n: "4", t: "Usage impact", sub: "13M Americans supported daily" }
  ];
  const tw = 2.15, th = 2.5, gap = 0.22;
  const startX = (SW - (tw * 4 + gap * 3)) / 2;
  const ty = 2.0;
  tiles.forEach((t, i) => {
    const tx = startX + i * (tw + gap);
    // image tile
    s.addShape(pres.shapes.RECTANGLE, { x: tx, y: ty, w: tw, h: 1.7, fill: { color: C.IMG_DARK } });
    fadedImageBlock(s, tx, ty, tw, 1.7, C.IMG_GREEN, "Image: Ford");
    // number square
    s.addShape(pres.shapes.RECTANGLE, { x: tx + 0.12, y: ty + 0.12, w: 0.5, h: 0.5, fill: { color: C.GREEN_ACCENT } });
    s.addText(t.n, { x: tx + 0.12, y: ty + 0.12, w: 0.5, h: 0.5, fontFace: F_HEAD, fontSize: 20, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
    // caption
    s.addText(t.t, { x: tx, y: ty + 1.8, w: tw, h: 0.4, fontFace: F_HEAD, fontSize: 13, bold: true, color: C.WHITE, align: "center", margin: 0 });
    s.addText(t.sub, { x: tx, y: ty + 2.15, w: tw, h: 0.35, fontFace: F_BODY, fontSize: 9, color: "CDEBE0", align: "center", margin: 0, lineSpacingMultiple: 0.92 });
  });

  sourceNote(s, "Images: Ford.", 0.5, SH - 0.35, 9.0);
}

// ============================================================
// Helper: section divider
// ============================================================
function sectionDivider(active, imgLabel) {
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  sectionNav(s, active);
  // image right
  imagePlaceholder(s, 3.55, 0, 6.45, SH, imgLabel, true);
  // big section title overlay on image bottom
  s.addShape(pres.shapes.RECTANGLE, { x: 3.55, y: SH - 1.5, w: 6.45, h: 1.5, fill: { color: C.IMG_DARK } });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.55, y: SH - 1.54, w: 6.45, h: 0.04, fill: { color: C.GREEN } });
  eyebrow(s, "SECTION", 3.85, SH - 1.32, C.GREEN_LIGHT);
  s.addText(active, {
    x: 3.85, y: SH - 1.05, w: 6.0, h: 0.7, fontFace: F_HEAD, fontSize: 30, bold: true, color: C.WHITE, margin: 0, valign: "top"
  });
  return s;
}

// SLIDE 6 — section employment
sectionDivider("Employment impact", "Image: Ford");

// ============================================================
// SLIDE 7 — F-Series jobs waterfall
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  // green sidebar with title
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "F-SERIES  ·  EMPLOYMENT", 0.35, 0.35);
  titleBox(s, "The F-Series supports ~500,000 American jobs, representing ~13–14 jobs for every direct Ford employee", 0.35, 0.65, 6.6, C.INK, 15);

  // y-axis label
  s.addText("US jobs attributable to the F-Series (thousands)", {
    x: 0.35, y: 1.55, w: 5, h: 0.25, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0
  });

  const steps = [
    { label: "Direct", mid: 37, val: "~37" },
    { label: "Suppliers", mid: 177, val: "~177" },
    { label: "Community jobs\n(suppliers)", mid: 145, val: "~138–153" },
    { label: "Dealers", mid: 73, val: "~73" },
    { label: "Community jobs\n(dealer suppliers)", mid: 42, val: "~39–45" },
    { label: "Dealer add", mid: 16, val: "~16", dark: true },
    { label: "Total", mid: 490, val: "~480–500", total: true }
  ];
  const wf = drawWaterfall(s, 0.35, 1.8, 6.5, 3.3, steps, 520, "k", d => d.val);

  // brackets
  // mfg & corporate: bars 0..2 (Direct, Suppliers, Community suppliers)
  const x0 = wf.plotX;
  const bw = wf.barW, bg = wf.barGap;
  bracket(s, x0 - 0.02, x0 + 3 * bw + 2 * bg - 0.02, wf.plotY - 0.12, "Mfg & Corporate: 9–10x manufacturing multiple");
  bracket(s, x0 + 3 * (bw + bg) - 0.02, x0 + 6 * (bw + bg) - 0.02, wf.plotY - 0.12, "Dealers: Job creation");
  bracket(s, x0 - 0.02, x0 + 6 * (bw + bg) - 0.02, wf.plotY - 0.42, "13–14x total multiple", C.INK);

  // example jobs row
  const ejY = 5.18;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: ejY, w: 6.5, h: 0.32, fill: { color: C.GREY_FIELD } });
  s.addText("E.g.  F-Series assembly line staff, Ford engineer  |  F-Series supplier machinist, community nurse  |  Dealer sales staff, vehicle technician  |  Dealer's accountant, community teacher", {
    x: 0.45, y: ejY, w: 6.3, h: 0.32, fontFace: F_BODY, fontSize: 7.5, color: C.INK_SOFT, margin: 0, valign: "middle"
  });

  // right image
  imagePlaceholder(s, 7.0, 0.5, 2.9, 4.4, "Image: Ford", false);

  sourceNote(s, "Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012, 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford.", 0.35, SH - 0.62, 6.5);
  sourceNote(s, "Note: Dealers attributable to F-Series sales are based on state-level F-Series sales volume. Jobs supported exclude any employment impact through truck usage or employment impact resulting from taxes paid.", 0.35, SH - 0.36, 6.5);
}

// ============================================================
// SLIDE 8 — Ford jobs waterfall
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "FORD  ·  EMPLOYMENT", 0.35, 0.35);
  titleBox(s, "Ford USA supports ~1 million American jobs, representing ~11–12 jobs for every direct Ford employee", 0.35, 0.65, 6.6, C.INK, 15);

  s.addText("US jobs attributable to Ford USA (thousands)", {
    x: 0.35, y: 1.55, w: 5, h: 0.25, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0
  });

  const steps = [
    { label: "Direct", mid: 87, val: "~87" },
    { label: "Suppliers", mid: 338, val: "~338" },
    { label: "Community jobs\n(suppliers)", mid: 287, val: "~271–304" },
    { label: "Dealers", mid: 178, val: "~178" },
    { label: "Community jobs\n(dealer suppliers)", mid: 108, val: "~98–118" },
    { label: "Dealer add", mid: 40, val: "~40", dark: true },
    { label: "Total", mid: 1035, val: "~1,010–1,060", total: true }
  ];
  const wf = drawWaterfall(s, 0.35, 1.8, 6.5, 3.3, steps, 1100, "k", d => d.val);

  const x0 = wf.plotX, bw = wf.barW, bg = wf.barGap;
  bracket(s, x0 - 0.02, x0 + 3 * bw + 2 * bg - 0.02, wf.plotY - 0.12, "Mfg & Corporate: 8–9x manufacturing multiple");
  bracket(s, x0 + 3 * (bw + bg) - 0.02, x0 + 6 * (bw + bg) - 0.02, wf.plotY - 0.12, "Dealers: Job creation");
  bracket(s, x0 - 0.02, x0 + 6 * (bw + bg) - 0.02, wf.plotY - 0.42, "11–12x total multiple", C.INK);

  const ejY = 5.18;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: ejY, w: 6.5, h: 0.32, fill: { color: C.GREY_FIELD } });
  s.addText("E.g.  Ford assembly line staff, Ford engineer  |  Ford supplier machinist, community nurse  |  Dealer sales staff, vehicle technician  |  Dealer's accountant, community teacher", {
    x: 0.45, y: ejY, w: 6.3, h: 0.32, fontFace: F_BODY, fontSize: 7.5, color: C.INK_SOFT, margin: 0, valign: "middle"
  });

  imagePlaceholder(s, 7.0, 0.5, 2.9, 4.4, "Image: Ford", false);

  sourceNote(s, "Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012, 2017); Ford government relations (2019); public dealer reports; BCG analysis; image: Ford.", 0.35, SH - 0.36, 6.5);
}

// SLIDE 9 — section GDP
sectionDivider("GDP impact", "Image: Ford");

// ============================================================
// SLIDE 10 — F-Series GDP waterfall
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  // emphasis green sidebar with title
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 2.6, h: SH, fill: { color: C.GREEN } });
  fadedImageBlock(s, 0, 0, 2.6, SH, C.IMG_GREEN, null);
  s.addShape(pres.shapes.RECTANGLE, { x: 2.6, y: 0, w: 0.05, h: SH, fill: { color: C.GREEN_DEEP } });

  eyebrow(s, "F-SERIES  ·  GDP", 0.3, 0.5, C.WHITE);
  titleBox(s, "The F-Series contributes ~$49 billion to US GDP through production and multiplier effects", 0.3, 0.85, 2.1, C.WHITE, 16);
  s.addText("US GDP contribution of the F-Series ($billions)", {
    x: 0.3, y: SH - 0.5, w: 2.1, h: 0.3, fontFace: F_BODY, fontSize: 8, color: "CDEBE0", italic: true, margin: 0
  });

  const steps = [
    { label: "Direct", mid: 11, val: "~$11B" },
    { label: "Suppliers", mid: 17, val: "~$17B" },
    { label: "Dealers\n(Sales)¹", mid: 3, val: "~$3B" },
    { label: "Dealers\n(After-sales)²", mid: 5, val: "~$5B" },
    { label: "Community\nimpact", mid: 13, val: "~$13B" },
    { label: "Total", mid: 49, val: "~$49B", total: true }
  ];
  const wf = drawWaterfall(s, 2.85, 0.9, 7.0, 3.0, steps, 55, "$", d => d.val);
  const x0 = wf.plotX, bw = wf.barW, bg = wf.barGap;
  bracket(s, x0 - 0.02, x0 + 4 * bw + 3 * bg - 0.02, wf.plotY - 0.12, "Product GDP contribution: Manufacturing and sales ($31B)");
  bracket(s, x0 + 4 * (bw + bg) - 0.02, x0 + 5 * (bw + bg) - 0.02, wf.plotY - 0.12, "Multiplier effect ($18B)");

  // category descriptions row
  const dy = 4.15;
  s.addShape(pres.shapes.RECTANGLE, { x: 2.85, y: dy, w: 7.0, h: 0.95, fill: { color: C.GREY_FIELD } });
  const cats = [
    "Ford activities such as R&D, vehicle assembly",
    "Supplier activities such as part manufacturing, professional services",
    "Retail sale of F-Series trucks",
    "Repairs, servicing, financing, and insurance on F-Series vehicles",
    "Employee respending on community industries such as food, health care, etc."
  ];
  const catW = 7.0 / 5;
  cats.forEach((c, i) => {
    s.addShape(pres.shapes.RECTANGLE, { x: 2.85 + i * catW, y: dy, w: catW, h: 0.04, fill: { color: i < 4 ? C.GREEN : C.GREEN_DARK } });
    s.addText(c, {
      x: 2.9 + i * catW, y: dy + 0.08, w: catW - 0.1, h: 0.82,
      fontFace: F_BODY, fontSize: 7.8, color: C.INK_SOFT, margin: 0, valign: "top", lineSpacingMultiple: 0.92
    });
  });

  sourceNote(s, "Sources: Bureau of Labor Statistics (2019); F-Series supplier spending (2019); F-Series P&L (2019); F-Series plant-level costs and headcounts (2019); RIMS II ratios (2012, 2017); Ford government relations (2019); public dealer reports; BCG analysis.", 2.85, SH - 0.62, 7.0);
  sourceNote(s, "¹Based on vehicle sales accounting for approximately 35% of dealer gross profits. ²Does not include services and repairs by non-Ford dealers.", 2.85, SH - 0.34, 7.0);
}

// ============================================================
// SLIDE 11 — Ford GDP waterfall (full width)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "FORD  ·  GDP", 0.35, 0.35);
  titleBox(s, "Ford USA contributes ~$100 billion to US GDP through production and multiplier effects", 0.35, 0.65, 9.2, C.INK, 17);
  s.addText("US GDP contribution of Ford USA ($billions)", {
    x: 0.35, y: 1.55, w: 6, h: 0.25, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0
  });

  const steps = [
    { label: "Direct", mid: 19, val: "~$19B" },
    { label: "Suppliers", mid: 32, val: "~$32B" },
    { label: "Dealers\n(Sales)", mid: 7, val: "~$7B" },
    { label: "Dealers\n(After-sales)", mid: 13, val: "~$13B" },
    { label: "Community\nimpact", mid: 29, val: "~$29B" },
    { label: "Total", mid: 100, val: "~$100B", total: true }
  ];
  const wf = drawWaterfall(s, 0.35, 1.8, 9.3, 3.1, steps, 110, "$", d => d.val);
  const x0 = wf.plotX, bw = wf.barW, bg = wf.barGap;
  bracket(s, x0 - 0.02, x0 + 4 * bw + 3 * bg - 0.02, wf.plotY - 0.12, "Product GDP contribution: Manufacturing and sales ($58B)");
  bracket(s, x0 + 4 * (bw + bg) - 0.02, x0 + 5 * (bw + bg) - 0.02, wf.plotY - 0.12, "Multiplier effect ($42B)");

  // category descriptions
  const dy = 4.75;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: dy, w: 9.3, h: 0.5, fill: { color: C.GREY_FIELD } });
  const cats = [
    "Ford R&D, vehicle assembly",
    "Supplier part manufacturing, professional services",
    "Retail sale of Ford vehicles",
    "Repairs, servicing, financing, insurance",
    "Employee respending on community industries"
  ];
  const catW = 9.3 / 5;
  cats.forEach((c, i) => {
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35 + i * catW, y: dy, w: catW, h: 0.04, fill: { color: i < 4 ? C.GREEN : C.GREEN_DARK } });
    s.addText(c, { x: 0.4 + i * catW, y: dy + 0.08, w: catW - 0.1, h: 0.4, fontFace: F_BODY, fontSize: 8, color: C.INK_SOFT, margin: 0, valign: "top", lineSpacingMultiple: 0.92 });
  });

  sourceNote(s, "Sources: Bureau of Labor Statistics (2019); Ford US supplier spending (2019); Ford US P&L (2019); RIMS II ratios (2012, 2017); Ford government relations (2019); public dealer reports; BCG analysis.", 0.35, SH - 0.32, 9.3);
}

// SLIDE 12 — section manufacturing
sectionDivider("Manufacturing impact", "Image: Ford");

// ============================================================
// SLIDE 13 — Mfg 2x line chart
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "MANUFACTURING", 0.35, 0.35);
  titleBox(s, "Ford assembled twice as many full-size pickups in the US as any competitor in 2019", 0.35, 0.65, 6.6, C.INK, 16);
  s.addText("Full-size pickup trucks assembled in the US (thousands)", {
    x: 0.35, y: 1.5, w: 6, h: 0.25, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0
  });

  // line chart manually
  const cx = 0.55, cy = 1.85, cw = 6.2, ch = 2.9;
  const years = [2010, 2011, 2012, 2013, 2014, 2015, 2016, 2017, 2018, 2019];
  const series = [
    { name: "Ford", color: C.GREEN, endLabel: "Ford", hero: true, vals: [640, 700, 760, 820, 880, 950, 1000, 1020, 1050, 1060] },
    { name: "FCA", color: C.GREY_BAR, vals: [430, 440, 460, 470, 480, 490, 500, 500, 490, 490] },
    { name: "GM", color: "A9B2BD", vals: [420, 430, 440, 450, 460, 470, 475, 478, 480, 480] },
    { name: "Toyota", color: "B8C0CA", vals: [175, 170, 165, 160, 155, 150, 145, 140, 135, 130] },
    { name: "Nissan", color: "C9CDD4", vals: [30, 30, 30, 30, 30, 30, 30, 30, 30, 30] }
  ];
  const yMax = 1200;
  const padL = 0.5, padB = 0.35, padT = 0.2, padR = 0.6;
  const plotW = cw - padL - padR, plotH = ch - padB - padT;
  const xFor = i => cx + padL + (plotW * i / (years.length - 1));
  const yFor = v => cy + padT + plotH - (v / yMax) * plotH;

  // gridlines
  for (let i = 0; i <= 4; i++) {
    const v = (yMax / 4) * i;
    const gy = yFor(v);
    s.addShape(pres.shapes.LINE, { x: cx + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v + "", { x: cx + padL - 0.45, y: gy - 0.1, w: 0.4, h: 0.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "right", margin: 0 });
  }
  // x labels
  years.forEach((yr, i) => {
    if (i % 2 === 0 || i === years.length - 1) {
      s.addText(yr + "", { x: xFor(i) - 0.25, y: cy + padT + plotH + 0.04, w: 0.5, h: 0.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0 });
    }
  });

  series.forEach(ser => {
    for (let i = 0; i < ser.vals.length - 1; i++) {
      s.addShape(pres.shapes.LINE, {
        x: xFor(i), y: yFor(ser.vals[i]), w: xFor(i + 1) - xFor(i), h: yFor(ser.vals[i + 1]) - yFor(ser.vals[i]),
        line: { color: ser.color, width: ser.hero ? 3 : 1.5 }
      });
    }
    // end dot + label
    const ex = xFor(ser.vals.length - 1), ey = yFor(ser.vals[ser.vals.length - 1]);
    s.addShape(pres.shapes.OVAL, { x: ex - 0.05, y: ey - 0.05, w: 0.1, h: 0.1, fill: { color: ser.color } });
    s.addText(ser.name, { x: ex + 0.08, y: ey - 0.13, w: 0.7, h: 0.25, fontFace: F_BODY, fontSize: ser.hero ? 10 : 8.5, bold: ser.hero, color: ser.hero ? C.GREEN_DARK : C.GREY_DARK, margin: 0 });
  });

  // 2.1x callout
  const fordE = yFor(1060), fcaE = yFor(490);
  s.addShape(pres.shapes.RECTANGLE, { x: xFor(9) + 0.5, y: (fordE + fcaE) / 2 - 0.18, w: 0.95, h: 0.36, fill: { color: C.GREEN } });
  s.addText("2.1x", { x: xFor(9) + 0.5, y: (fordE + fcaE) / 2 - 0.18, w: 0.95, h: 0.36, fontFace: F_HEAD, fontSize: 16, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });

  // mini Ford oval label near ford line
  s.addText("Ford", { x: xFor(5) - 0.3, y: yFor(950) - 0.32, w: 0.8, h: 0.22, fontFace: F_HEAD, fontSize: 9, bold: true, color: C.GREEN_DARK, margin: 0 });

  // right image
  imagePlaceholder(s, 7.05, 0.55, 2.85, 4.3, "Image: Ford", false);

  sourceNote(s, "Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data (see IHS disclaimer); BCG analysis; image: Ford.", 0.35, SH - 0.36, 6.6);
  sourceNote(s, "Note: GM pickup truck brands include Sierra and Silverado.", 0.35, SH - 0.2, 6.6);
}

// ============================================================
// SLIDE 14 — Mfg one in five (stacked bars + table)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "MANUFACTURING", 0.35, 0.35);
  titleBox(s, "Ford is responsible for one in five vehicles assembled in the US", 0.35, 0.65, 6.4, C.INK, 16);

  // image left
  imagePlaceholder(s, 0.35, 1.5, 2.3, 3.4, "Image: Ford", false);

  // stacked bar chart right area
  s.addText("% of US vehicle assembly", { x: 2.85, y: 1.45, w: 4, h: 0.25, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0 });
  const cx = 2.85, cy = 1.78, cw = 4.5, ch = 2.9;
  const years = ["2015", "2016", "2017", "2018", "2019"];
  const makers = [
    { name: "Ford", color: C.GREEN, vals: [21, 20, 22, 21, 20] },
    { name: "GM", color: "4A6B5E", vals: [18, 20, 19, 18, 16] },
    { name: "FCA", color: "6B8C7E", vals: [15, 13, 11, 13, 13] },
    { name: "Toyota", color: "8AA89C", vals: [11, 11, 12, 11, 11] },
    { name: "Honda", color: "A8C2B6", vals: [11, 11, 11, 11, 11] },
    { name: "Others", color: "5A6573", vals: [25, 25, 26, 25, 28] }
  ];
  const padL = 0.4, padB = 0.4, padT = 0.1, padR = 0.1;
  const plotW = cw - padL - padR, plotH = ch - padB - padT;
  const barGap = 0.25;
  const barW = (plotW - barGap * (years.length - 1)) / years.length;

  // y axis gridlines
  for (let i = 0; i <= 4; i++) {
    const v = i * 25;
    const gy = cy + padT + plotH - (v / 100) * plotH;
    s.addShape(pres.shapes.LINE, { x: cx + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v + "%", { x: cx + padL - 0.42, y: gy - 0.1, w: 0.38, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "right", margin: 0 });
  }

  years.forEach((yr, ci) => {
    const bx = cx + padL + ci * (barW + barGap);
    let cum = 0;
    makers.forEach(m => {
      const segH = (m.vals[ci] / 100) * plotH;
      const sy = cy + padT + plotH - cum - segH;
      s.addShape(pres.shapes.RECTANGLE, { x: bx, y: sy, w: barW, h: segH, fill: { color: m.color } });
      cum += segH;
    });
    s.addText(yr, { x: bx - 0.05, y: cy + padT + plotH + 0.05, w: barW + 0.1, h: 0.22, fontFace: F_BODY, fontSize: 8.5, color: C.GREY_DARK, align: "center", margin: 0 });
    // 20% label on ford segment
    s.addText(makers[0].vals[ci] + "%", { x: bx - 0.05, y: cy + padT + plotH - (makers[0].vals[ci] / 100) * plotH / 2 - 0.3, w: barW + 0.1, h: 0.2, fontFace: F_BODY, fontSize: 8, bold: true, color: C.WHITE, align: "center", margin: 0 });
  });

  // legend
  const legY = 4.78;
  let lx = 2.85;
  makers.forEach(m => {
    s.addShape(pres.shapes.RECTANGLE, { x: lx, y: legY, w: 0.16, h: 0.16, fill: { color: m.color } });
    s.addText(m.name, { x: lx + 0.2, y: legY - 0.03, w: 0.8, h: 0.22, fontFace: F_BODY, fontSize: 8, color: C.INK_SOFT, margin: 0 });
    lx += 0.95;
  });

  // side table
  const tx = 7.5, ty = 1.55;
  s.addText("Vehicles assembled (2019, thousands)", { x: tx, y: ty - 0.2, w: 2.3, h: 0.25, fontFace: F_BODY, fontSize: 8.5, bold: true, color: C.INK, margin: 0 });
  const rows = [
    ["Ford", "2,170", true],
    ["GM", "1,677", false],
    ["FCA", "1,420", false],
    ["Toyota", "1,195", false],
    ["Honda", "1,205", false],
    ["Others¹", "2,926", false],
    ["Total", "10,593", true]
  ];
  let ry = ty + 0.12;
  rows.forEach((r, i) => {
    if (i === rows.length - 1) {
      s.addShape(pres.shapes.RECTANGLE, { x: tx, y: ry, w: 2.25, h: 0.3, fill: { color: C.GREY_FIELD } });
    } else if (r[2]) {
      s.addShape(pres.shapes.RECTANGLE, { x: tx, y: ry, w: 2.25, h: 0.3, fill: { color: C.GREEN_LIGHT } });
    }
    s.addText(r[0], { x: tx + 0.1, y: ry, w: 1.4, h: 0.3, fontFace: F_BODY, fontSize: 9, bold: r[2], color: r[2] ? C.GREEN_DARK : C.INK, margin: 0, valign: "middle" });
    s.addText(r[1], { x: tx + 1.3, y: ry, w: 0.9, h: 0.3, fontFace: F_BODY, fontSize: 9, bold: r[2], color: r[2] ? C.GREEN_DARK : C.INK, align: "right", margin: 0, valign: "middle" });
    ry += 0.32;
  });

  sourceNote(s, "Sources: Based on IHS Markit CYE 2019 US Light Vehicle Production data; BCG analysis; image: Ford.", 0.35, SH - 0.36, 9.2);
  sourceNote(s, "¹Including BMW, Daimler, Geely, Hyundai, Karma, Mercedes-Benz, Navistar, Renault-Nissan-Mitsubishi, Kia, Tesla, Volkswagen.", 0.35, SH - 0.2, 9.2);
}

// ============================================================
// SLIDE 15 — American made scatter
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "MANUFACTURING", 0.35, 0.35);
  titleBox(s, "An external study confirms the F-150 is the most American-made full-size pickup", 0.35, 0.65, 6.6, C.INK, 15);
  s.addText("American University's 2019 Made in America Auto Index found that the F-150 is the most American-made full-size pickup", {
    x: 0.35, y: 1.3, w: 6.6, h: 0.4, fontFace: F_BODY, fontSize: 9.5, color: C.GREY_DARK, italic: true, margin: 0, lineSpacingMultiple: 0.95
  });

  // scatter
  const cx = 0.6, cy = 1.85, cw = 6.3, ch = 3.0;
  const xMin = 0, xMax = 500, yMin = 50, yMax = 80;
  const padL = 0.55, padB = 0.45, padT = 0.2, padR = 0.3;
  const plotW = cw - padL - padR, plotH = ch - padB - padT;
  const xFor = v => cx + padL + (v / xMax) * plotW;
  const yFor = v => cy + padT + plotH - ((v - yMin) / (yMax - yMin)) * plotH;

  // gridlines x
  [0, 100, 200, 300, 400, 500].forEach(v => {
    const gx = xFor(v);
    s.addShape(pres.shapes.LINE, { x: gx, y: cy + padT, w: 0, h: plotH, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v + "", { x: gx - 0.2, y: cy + padT + plotH + 0.04, w: 0.4, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "center", margin: 0 });
  });
  [50, 60, 70, 80].forEach(v => {
    const gy = yFor(v);
    s.addShape(pres.shapes.LINE, { x: cx + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v + "", { x: cx + padL - 0.4, y: gy - 0.1, w: 0.35, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "right", margin: 0 });
  });
  // axis titles
  s.addText("Vehicles sold 2019 (thousands)", { x: cx + padL, y: cy + padT + plotH + 0.24, w: plotW, h: 0.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0 });
  s.addText("Kogod Made in America Index¹", { x: cx - 0.05, y: cy + padT + plotH / 2, w: 0.5, h: 1.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0, rotate: 270 });

  const pts = [
    { name: "F-150", x: 560, y: 78, hero: true },
    { name: "Canyon", x: 110, y: 78 },
    { name: "Colorado", x: 120, y: 78 },
    { name: "Ridgeline", x: 30, y: 77 },
    { name: "Tacoma", x: 250, y: 71 },
    { name: "Tundra", x: 110, y: 70 },
    { name: "Sierra 1500", x: 180, y: 68 },
    { name: "Silverado 1500", x: 440, y: 68 },
    { name: "Ram 1500", x: 430, y: 66 },
    { name: "Titan", x: 30, y: 59 },
    { name: "Ranger", x: 75, y: 61 },
    { name: "Frontier", x: 75, y: 52 }
  ];
  pts.forEach(p => {
    const px = xFor(Math.min(p.x, xMax)), py = yFor(p.y);
    const col = p.hero ? C.GREEN : C.GREY_BAR;
    const sz = p.hero ? 0.18 : 0.11;
    s.addShape(pres.shapes.OVAL, { x: px - sz / 2, y: py - sz / 2, w: sz, h: sz, fill: { color: col }, line: { color: col, width: 0 } });
    s.addText(p.name, {
      x: px + sz / 2 + 0.02, y: py - 0.1, w: 1.1, h: 0.2,
      fontFace: F_BODY, fontSize: p.hero ? 9 : 7, bold: p.hero, color: p.hero ? C.GREEN_DARK : C.GREY_DARK, margin: 0
    });
  });

  // annotation arrow to F-150
  const fx = xFor(500) - 0.1, fy = yFor(78);
  s.addShape(pres.shapes.RECTANGLE, { x: fx - 1.7, y: fy - 0.7, w: 1.65, h: 0.5, fill: { color: C.GREEN } });
  s.addText("F-150 leads in sales\nand American-made", { x: fx - 1.68, y: fy - 0.7, w: 1.6, h: 0.5, fontFace: F_BODY, fontSize: 7.5, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0, lineSpacingMultiple: 0.9 });
  s.addShape(pres.shapes.LINE, { x: fx - 0.05, y: fy - 0.2, w: 0.25, h: 0.2, line: { color: C.GREEN_DARK, width: 1.5 } });

  // right image
  imagePlaceholder(s, 7.05, 0.55, 2.85, 4.3, "Image: Ford", false);

  sourceNote(s, "Sources: Made in America Auto Index (Kogod School of Business at American University); BCG analysis; image: Ford.", 0.35, SH - 0.2, 6.6);
}

// ============================================================
// SLIDE 16 — Patents bubble scatter
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "MANUFACTURING  ·  INNOVATION", 0.35, 0.35);
  titleBox(s, "Ford is a leader in the automotive industry for combined quality and recency of patent filings", 0.35, 0.65, 6.6, C.INK, 15);
  s.addText("Average Competitive Impact™ (patent economic value) vs Freshness % (2017)", {
    x: 0.35, y: 1.3, w: 6.6, h: 0.3, fontFace: F_BODY, fontSize: 9.5, color: C.GREY_DARK, italic: true, margin: 0
  });

  // image left
  imagePlaceholder(s, 0.35, 1.7, 2.3, 3.3, "Image: Ford", false);

  // bubble scatter right of image
  const cx = 2.85, cy = 1.75, cw = 6.8, ch = 3.1;
  const xMin = 0, xMax = 45, yMin = 0.5, yMax = 3.0;
  const padL = 0.5, padB = 0.5, padT = 0.15, padR = 0.3;
  const plotW = cw - padL - padR, plotH = ch - padB - padT;
  const xFor = v => cx + padL + (v / xMax) * plotW;
  const yFor = v => cy + padT + plotH - ((v - yMin) / (yMax - yMin)) * plotH;

  // grids
  [0, 10, 20, 30, 40].forEach(v => {
    const gx = xFor(v);
    s.addShape(pres.shapes.LINE, { x: gx, y: cy + padT, w: 0, h: plotH, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v + "", { x: gx - 0.2, y: cy + padT + plotH + 0.04, w: 0.4, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "center", margin: 0 });
  });
  [0.5, 1.0, 1.5, 2.0, 2.5, 3.0].forEach(v => {
    const gy = yFor(v);
    s.addShape(pres.shapes.LINE, { x: cx + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    s.addText(v.toFixed(1), { x: cx + padL - 0.42, y: gy - 0.1, w: 0.38, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "right", margin: 0 });
  });
  s.addText("Freshness % (2017)", { x: cx + padL, y: cy + padT + plotH + 0.24, w: plotW, h: 0.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0 });
  s.addText("Avg Competitive Impact™", { x: cx - 0.1, y: cy + padT + plotH / 2, w: 0.5, h: 1.2, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0, rotate: 270 });

  const bubbles = [
    { name: "Ford", x: 37, y: 1.8, size: 0.32, hero: true },
    { name: "Tesla", x: 38, y: 2.7, size: 0.14 },
    { name: "FCA", x: 35, y: 1.5, size: 0.2 },
    { name: "GM", x: 35, y: 1.2, size: 0.34 },
    { name: "Honda", x: 35, y: 0.8, size: 0.22 },
    { name: "Volkswagen", x: 36, y: 0.7, size: 0.36 },
    { name: "Toyota", x: 33, y: 0.7, size: 0.38 },
    { name: "Nissan", x: 8, y: 0.7, size: 0.3 }
  ];
  bubbles.forEach(b => {
    const px = xFor(b.x), py = yFor(b.y);
    const col = b.hero ? C.GREEN : C.GREY_BAR;
    s.addShape(pres.shapes.OVAL, { x: px - b.size / 2, y: py - b.size / 2, w: b.size, h: b.size, fill: { color: col }, line: { color: col, width: 0 } });
    s.addText(b.name, {
      x: px + b.size / 2 - 0.1, y: py + b.size / 2 - 0.04, w: 1.2, h: 0.2,
      fontFace: F_BODY, fontSize: b.hero ? 9 : 7.5, bold: b.hero, color: b.hero ? C.GREEN_DARK : C.GREY_DARK, margin: 0
    });
  });

  // annotation to Ford
  const fx = xFor(37), fy = yFor(1.8);
  s.addText("Ford leads in Competitive\nImpact and Freshness", {
    x: fx - 1.7, y: fy - 0.95, w: 1.55, h: 0.5, fontFace: F_BODY, fontSize: 7.5, bold: true, color: C.GREEN_DARK, align: "right", margin: 0, lineSpacingMultiple: 0.9
  });
  s.addShape(pres.shapes.LINE, { x: fx - 0.15, y: fy - 0.45, w: 0.18, h: 0.45, line: { color: C.GREEN_DARK, width: 1.2 } });

  // legend bubble
  s.addText("◯ 10,000 patent families", { x: cx + padL, y: cy + padT + plotH - 0.3, w: 2, h: 0.22, fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, margin: 0 });

  sourceNote(s, "Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics; image: Ford.", 0.35, SH - 0.2, 9.2);
}

// ============================================================
// SLIDE 17 — Patents industries (2x4 grid)
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  // emphasis sidebar
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 2.7, h: SH, fill: { color: C.GREEN } });
  fadedImageBlock(s, 0, 0, 2.7, SH, C.IMG_GREEN, null);
  s.addShape(pres.shapes.RECTANGLE, { x: 2.7, y: 0, w: 0.05, h: SH, fill: { color: C.GREEN_DEEP } });

  eyebrow(s, "ILLUSTRATIVE EXAMPLES", 0.3, 0.5, C.WHITE);
  titleBox(s, "Ford's IP is supporting innovation across industries", 0.3, 0.85, 2.2, C.WHITE, 16);

  // stat callout
  s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 2.3, w: 2.1, h: 1.0, fill: { color: C.GREEN_DEEP } });
  s.addText("~23,000", { x: 0.3, y: 2.35, w: 2.1, h: 0.55, fontFace: F_HEAD, fontSize: 30, bold: true, color: C.WHITE, align: "center", margin: 0 });
  s.addText("times cited across different industries (2013–2017)", { x: 0.35, y: 2.9, w: 2.0, h: 0.4, fontFace: F_BODY, fontSize: 8.5, color: "CDEBE0", align: "center", margin: 0, lineSpacingMultiple: 0.92 });

  s.addText("Ford patents are cited in innovative new products across industries, from agriculture to biopharma.", {
    x: 0.3, y: 3.5, w: 2.1, h: 1.0, fontFace: F_BODY, fontSize: 9, color: C.WHITE, margin: 0, lineSpacingMultiple: 0.95
  });

  // right: 2x4 grid
  const gx = 2.95, gy = 0.55;
  const gw = 6.9, gh = 4.3;
  // header row
  s.addShape(pres.shapes.RECTANGLE, { x: gx, y: gy, w: 1.7, h: 0.35, fill: { color: C.GREEN_DARK } });
  s.addText("Industry", { x: gx, y: gy, w: 1.7, h: 0.35, fontFace: F_BODY, fontSize: 9, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: gx + 1.7, y: gy, w: gw - 1.7, h: 0.35, fill: { color: C.GREEN_DARK } });
  s.addText("Citing patent", { x: gx + 1.7, y: gy, w: gw - 1.7, h: 0.35, fontFace: F_BODY, fontSize: 9, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });

  const items = [
    ["Aircraft monitoring", "Aircraft-operating-data monitor provides integrated view of asset health"],
    ["Surgical robotics", "System for controlling articulating arm as part of confidence-based robot-assisted surgery"],
    ["Exercise machine", "Exercise program based on real-world routes, including video display and topographical simulation"],
    ["Vision technology", "Machine-learning program analyzes body language to improve human–robot interaction"],
    ["Medtech devices", "Medical treatment device and method for stimulating neurons of a patient"],
    ["Health care / pharmacy", "Controlled release of peptide formulations to deliver treatment to administration devices"],
    ["Audio technology", "Voice-activated virtual assistant retrieves and delivers info via a wireless earpiece"],
    ["Home automation", "Detection and mitigation of harmful gases via integration with home automation systems"]
  ];
  const cols = 2, rowsN = 4;
  const cellW = gw / cols, cellH = (gh - 0.35) / rowsN;
  items.forEach((it, i) => {
    const r = Math.floor(i / cols), c = i % cols;
    const x = gx + c * cellW, y = gy + 0.35 + r * cellH;
    if (r % 2 === 0) {
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: cellW, h: cellH, fill: { color: C.GREY_LIGHT } });
    }
    // icon square
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.08, y: y + 0.12, w: 0.32, h: 0.32, fill: { color: C.GREEN } });
    s.addText(String(i + 1), { x: x + 0.08, y: y + 0.12, w: 0.32, h: 0.32, fontFace: F_HEAD, fontSize: 11, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });
    s.addText(it[0], { x: x + 0.48, y: y + 0.1, w: cellW - 0.55, h: 0.35, fontFace: F_HEAD, fontSize: 10, bold: true, color: C.INK, margin: 0, valign: "top", lineSpacingMultiple: 0.9 });
    s.addText(it[1], { x: x + 0.48, y: y + 0.48, w: cellW - 0.55, h: cellH - 0.55, fontFace: F_BODY, fontSize: 8.5, color: C.INK_SOFT, margin: 0, valign: "top", lineSpacingMultiple: 0.92 });
  });

  sourceNote(s, "Sources: LexisNexis PatentSight; BCG Center for Growth & Innovation Analytics.", 0.3, SH - 0.2, 9.2);
}

// SLIDE 18 — section usage
sectionDivider("Usage impact", "Image: Ford");

// ============================================================
// SLIDE 19 — Usage equation hero
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.IMG_GREEN };
  fadedImageBlock(s, 0, 0, SW, SH, C.IMG_GREEN, null);
  // overlay dark panel for equation left 2/3
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 6.7, h: SH, fill: { color: C.IMG_DARK, transparency: 12 } });

  eyebrow(s, "USAGE  ·  F-SERIES", 0.5, 0.5, C.GREEN_LIGHT);
  titleBox(s, "F-Series trucks are used by and support up to 13 million Americans in their daily work", 0.5, 0.85, 6.0, C.WHITE, 17);

  // equation
  const eqY = 2.5;
  const parts = [
    { val: "~17M¹", sub: "F-Series on the road", cap: "Vehicle in operation data" },
    { op: "×", val: "26–35%", sub: "estimated in commercial use", cap: "Registration info, quantitative analysis, expert interviews" },
    { op: "×", val: "2.1–2.4", sub: "average truck occupancy", cap: "Usage intensity estimates via expert interviews" },
    { op: "=", val: "13M", sub: "Americans in daily work", cap: null, hero: true }
  ];
  const partW = 1.45;
  let px = 0.5;
  parts.forEach((p, i) => {
    if (p.op) {
      s.addText(p.op, { x: px - 0.32, y: eqY + 0.25, w: 0.3, h: 0.5, fontFace: F_HEAD, fontSize: 24, bold: true, color: C.GREEN_LIGHT, align: "center", margin: 0 });
      px += 0.05;
    }
    const boxH = p.hero ? 1.1 : 0.95;
    s.addShape(pres.shapes.RECTANGLE, { x: px, y: eqY, w: partW, h: boxH, fill: { color: p.hero ? C.GREEN : "2E4A5A" } });
    s.addText(p.val, { x: px, y: eqY + 0.08, w: partW, h: 0.55, fontFace: F_HEAD, fontSize: p.hero ? 30 : 22, bold: true, color: C.WHITE, align: "center", margin: 0 });
    s.addText(p.sub, { x: px + 0.08, y: eqY + 0.6, w: partW - 0.16, h: 0.3, fontFace: F_BODY, fontSize: 8.5, color: p.hero ? "EAF6F1" : "C9D6DE", align: "center", margin: 0, lineSpacingMultiple: 0.9 });
    if (p.cap) {
      s.addText(p.cap, { x: px, y: eqY + boxH + 0.04, w: partW, h: 0.4, fontFace: F_BODY, fontSize: 7, color: "AEC0CC", italic: true, align: "center", margin: 0, lineSpacingMultiple: 0.9 });
    }
    px += partW + 0.18;
  });

  // arrow + result line
  s.addText("→  Representing approximately 8% of the US labor force.", {
    x: 0.5, y: 4.25, w: 6.0, h: 0.4, fontFace: F_HEAD, fontSize: 14, bold: true, color: C.GREEN_LIGHT, margin: 0
  });

  // right sidebar
  const sx = 6.8;
  s.addShape(pres.shapes.RECTANGLE, { x: sx, y: 0, w: SW - sx, h: SH, fill: { color: C.GREY_LIGHT } });
  s.addShape(pres.shapes.RECTANGLE, { x: sx, y: 0, w: 0.06, h: SH, fill: { color: C.GREEN } });
  s.addText("Workers supported by the F-Series", { x: sx + 0.2, y: 0.55, w: 2.9, h: 0.6, fontFace: F_HEAD, fontSize: 13, bold: true, color: C.INK, margin: 0, lineSpacingMultiple: 0.95 });
  s.addText("F-Series trucks support workers in their daily jobs across all major industries, including:", {
    x: sx + 0.2, y: 1.2, w: 2.9, h: 0.6, fontFace: F_BODY, fontSize: 9, color: C.INK_SOFT, margin: 0, lineSpacingMultiple: 0.95
  });
  const workers = ["Construction workers", "Farmers and ranchers", "Independent contractors", "Delivery service people", "Emergency vehicle drivers"];
  workers.forEach((w, i) => {
    s.addShape(pres.shapes.OVAL, { x: sx + 0.22, y: 1.95 + i * 0.45 + 0.08, w: 0.12, h: 0.12, fill: { color: C.GREEN } });
    s.addText(w, { x: sx + 0.45, y: 1.95 + i * 0.45, w: 2.6, h: 0.3, fontFace: F_BODY, fontSize: 10.5, color: C.INK, margin: 0, valign: "middle" });
  });

  sourceNote(s, "Sources: Expert interviews; BCG analysis.", sx + 0.2, SH - 0.4, 2.9);
  sourceNote(s, "¹16.6 million F-Series in operation based on IHS Markit Vehicles in Operation (VIO) in the US as of 4/1/20 (see IHS disclaimer).", 0.5, SH - 0.32, 6.1);
}

// ============================================================
// Helper: comparison bar chart (vertical)
// ============================================================
function comparisonBars(slide, ox, oy, ow, oh, data, yMax, heroIndex, footnote) {
  const padL = 0.55, padB = 0.95, padT = 0.2, padR = 0.25;
  const plotW = ow - padL - padR, plotH = oh - padB - padT;
  const n = data.length;
  const barGap = 0.12;
  const barW = (plotW - barGap * (n - 1)) / n;
  const scale = plotH / yMax;

  // y axis gridlines
  for (let i = 0; i <= 5; i++) {
    const v = (yMax / 5) * i;
    const gy = oy + padT + plotH - v * scale;
    slide.addShape(pres.shapes.LINE, { x: ox + padL, y: gy, w: plotW, h: 0, line: { color: "E6E8EC", width: 0.5 } });
    slide.addText(v + "", { x: ox + padL - 0.42, y: gy - 0.1, w: 0.38, h: 0.2, fontFace: F_BODY, fontSize: 7.5, color: C.GREY_DARK, align: "right", margin: 0 });
  }

  data.forEach((d, i) => {
    const bx = ox + padL + i * (barW + barGap);
    const bh = d.value * scale;
    const by = oy + padT + plotH - bh;
    const isHero = i === heroIndex;
    const col = isHero ? C.GREEN : C.GREY_BAR;
    slide.addShape(pres.shapes.RECTANGLE, { x: bx, y: by, w: barW, h: bh, fill: { color: col } });
    // value label
    slide.addText(d.value + "", {
      x: bx - 0.08, y: by - 0.26, w: barW + 0.16, h: 0.22,
      fontFace: F_BODY, fontSize: 8.5, bold: isHero, color: isHero ? C.GREEN_DARK : C.INK, align: "center", margin: 0
    });
    // category label
    slide.addText(d.label, {
      x: bx - 0.12, y: oy + padT + plotH + 0.05, w: barW + 0.24, h: 0.55,
      fontFace: F_BODY, fontSize: 7.5, color: isHero ? C.GREEN_DARK : C.INK_SOFT, bold: isHero, align: "center", valign: "top", margin: 0, lineSpacingMultiple: 0.9
    });
    // multiplier
    slide.addText(d.mult, {
      x: bx - 0.12, y: oy + padT + plotH + 0.5, w: barW + 0.24, h: 0.22,
      fontFace: F_BODY, fontSize: 8, color: C.GREY_DARK, align: "center", margin: 0
    });
  });

  // multiplier row header
  slide.addShape(pres.shapes.LINE, { x: ox + padL, y: oy + padT + plotH + 0.46, w: plotW, h: 0, line: { color: "D6D9DE", width: 0.75, dashType: "dash" } });
  slide.addText("F-Series relative size", { x: ox + padL, y: oy + padT + plotH + 0.62, w: plotW, h: 0.2, fontFace: F_BODY, fontSize: 8, bold: true, color: C.GREY_DARK, align: "center", margin: 0 });
}

// ============================================================
// SLIDE 20 — Consumer products comparison
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.IMG_GREEN };
  fadedImageBlock(s, 0, 0, SW, SH, C.IMG_GREEN, null);
  // content panel
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: SW, h: 1.2, fill: { color: C.WHITE } });
  eyebrow(s, "USAGE  ·  COMPARISON", 0.4, 0.3);
  titleBox(s, "The F-Series is among the largest US consumer products — bigger than Android and combined major sports leagues", 0.4, 0.6, 9.2, C.INK, 15);

  // chart area white panel
  s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 1.35, w: 9.4, h: 3.7, fill: { color: C.WHITE } });
  s.addText("Revenue ($billions)", { x: 0.4, y: 1.42, w: 4, h: 0.22, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0 });

  const data = [
    { label: "iPhone (US)¹", value: 55, mult: "0.8x" },
    { label: "Ford F-Series (US)²", value: 42, mult: "—", hero: true },
    { label: "Android OS (US)³", value: 36, mult: "1.2x" },
    { label: "Disney experiences⁴", value: 32, mult: "1.3x" },
    { label: "US refrigerators⁵", value: 19, mult: "2.2x" },
    { label: "Budweiser", value: 15, mult: "2.8x" },
    { label: "NFL", value: 15, mult: "2.8x" },
    { label: "MLB", value: 11, mult: "3.8x" },
    { label: "NBA", value: 9, mult: "4.7x" },
    { label: "NHL", value: 5, mult: "8.5x" }
  ];
  const heroIdx = 1;
  comparisonBars(s, 0.3, 1.65, 9.4, 3.35, data, 60, heroIdx);

  // bracket over sports leagues (bars 6..9 => NFL,MLB,NBA,NHL)
  const ox = 0.3, padL = 0.55, padR = 0.25, barGap = 0.12;
  const plotW = 9.4 - padL - padR;
  const barW = (plotW - barGap * 9) / 10;
  const bx6 = ox + padL + 6 * (barW + barGap);
  const bx10 = ox + padL + 10 * (barW + barGap) - barGap;
  bracket(s, bx6, bx10, 1.85 + 0.2, "Major sports leagues' combined revenue ~$40B", C.INK);

  // small truck image atop hero bar
  const hbx = ox + padL + heroIdx * (barW + barGap);
  const hh = 42 * (3.35 - 0.95 - 0.2) / 60;
  const hy = 1.65 + 0.2 + (3.35 - 0.95 - 0.2) - hh;
  s.addShape(pres.shapes.RECTANGLE, { x: hbx + barW / 2 - 0.18, y: hy - 0.36, w: 0.36, h: 0.28, fill: { color: C.IMG_DARK } });
  s.addText("F", { x: hbx + barW / 2 - 0.18, y: hy - 0.36, w: 0.36, h: 0.28, fontFace: F_HEAD, fontSize: 12, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });

  sourceNote(s, "Sources: Company financial statements; Google legal disclosures; Forbes; IDC; Euromonitor; Chicago Tribune; BCG analysis.", 0.4, SH - 0.3, 9.2);
}

// ============================================================
// SLIDE 21 — Company comparison
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.12, h: SH, fill: { color: C.GREEN } });
  eyebrow(s, "USAGE  ·  COMPARISON", 0.35, 0.3);
  titleBox(s, "The F-Series alone generated more revenue than many recognizable companies in 2019", 0.35, 0.6, 9.3, C.INK, 16);
  s.addText("2019 revenue ($billions)", { x: 0.4, y: 1.45, w: 4, h: 0.22, fontFace: F_BODY, fontSize: 9, color: C.GREY_DARK, italic: true, margin: 0 });

  const data = [
    { label: "Ford F-Series (US)¹", value: 42, mult: "—", hero: true },
    { label: "McDonald's (US)²", value: 40, mult: "1.0x" },
    { label: "Nike", value: 39, mult: "1.1x" },
    { label: "John Deere", value: 39, mult: "1.1x" },
    { label: "Coca-Cola", value: 37, mult: "1.1x" },
    { label: "Starbucks²", value: 31, mult: "1.4x" },
    { label: "Capital One", value: 28, mult: "1.5x" },
    { label: "Visa", value: 23, mult: "1.8x" },
    { label: "Tesla³", value: 21, mult: "2.0x" },
    { label: "Netflix", value: 20, mult: "2.1x" },
    { label: "Uber", value: 14, mult: "3.0x" },
    { label: "Twitter", value: 3, mult: "12.2x" }
  ];
  comparisonBars(s, 0.3, 1.7, 9.5, 3.4, data, 48, 0);

  // small truck atop hero bar
  const ox = 0.3, padL = 0.55, padR = 0.25, barGap = 0.12;
  const plotW = 9.5 - padL - padR;
  const barW = (plotW - barGap * 11) / 12;
  const hbx = ox + padL + 0 * (barW + barGap);
  const hh = 42 * (3.4 - 0.95 - 0.2) / 48;
  const hy = 1.7 + 0.2 + (3.4 - 0.95 - 0.2) - hh;
  s.addShape(pres.shapes.RECTANGLE, { x: hbx + barW / 2 - 0.16, y: hy - 0.34, w: 0.32, h: 0.26, fill: { color: C.IMG_DARK } });
  s.addText("F", { x: hbx + barW / 2 - 0.16, y: hy - 0.34, w: 0.32, h: 0.26, fontFace: F_HEAD, fontSize: 11, bold: true, color: C.WHITE, align: "center", valign: "middle", margin: 0 });

  sourceNote(s, "Sources: Company financial statements; BCG analysis.", 0.35, SH - 0.5, 9.3);
  sourceNote(s, "¹F-Series North American total sales of ~$49 billion. ²Includes franchise revenues. ³Excludes energy generation and storage and services segments.", 0.35, SH - 0.24, 9.3);
}

// ---------- Write file ----------
const outPath = "/Users/jackzheng/pptx_ablations/outputs/ford_glm5.2_pptx-skill.pptx";
pres.writeFile({ fileName: outPath }).then(f => {
  console.log("Wrote " + f);
}).catch(e => {
  console.error("Error: " + e);
});