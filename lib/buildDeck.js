const pptxgen = require("pptxgenjs");

/**
 * Builds the investor-update deck from parsed MIS data and returns it as a Buffer.
 * `parsed` must match the shape returned by parseWorkbook(): { monthly, opexBreakup, companyName }
 */
async function buildDeck(parsed) {

// ---------- Palette (matches the web dashboard) ----------
const INK = "0F1720";
const PANEL = "161F2C";
const BORDER = "26323F";
const TEAL = "3ED7B8";
const AMBER = "E8A33D";
const CORAL = "E8654F";
const MUTE = "9FB0C0";
const TEXT = "EAF0F4";

const FONT = "Arial";

// ---------- Real data, from the parsed upload ----------
const COMPANY_NAME = parsed.companyName || "Your Company";
const monthly = parsed.monthly;
const months = monthly.map((m) => m.month);
const opexBreakup = (parsed.opexBreakup || []).slice().sort((a, b) => b.value - a.value);
const OPEX_COLORS = [TEAL, AMBER, CORAL, "6E9BE8", "B98CE8", "4C5A6B", "8FD694", "E89ACB"];

if (monthly.length === 0) {
  throw new Error("No monthly data in the parsed file — nothing to generate.");
}

const withCalc = monthly.map((m) => {
  const gross = m.revenue - m.cogs;
  const ebitda = gross - m.opex;
  const hasCash = m.openingCash != null && m.closingCash != null;
  const burn = hasCash ? m.openingCash - m.closingCash : null;
  return {
    ...m, gross,
    grossMargin: m.revenue ? (gross / m.revenue) * 100 : null,
    ebitda,
    ebitdaMargin: m.revenue ? (ebitda / m.revenue) * 100 : null,
    burn,
  };
});
const last = withCalc[withCalc.length - 1];
const prev = withCalc.length > 1 ? withCalc[withCalc.length - 2] : null;
const revGrowth = prev && prev.revenue ? ((last.revenue - prev.revenue) / prev.revenue) * 100 : null;
const runwayMonths = last.burn && last.burn > 0 && last.closingCash != null ? last.closingCash / last.burn : null;

const fmtINR = (n) => {
  if (n == null || isNaN(n)) return "\u2014";
  const abs = Math.abs(n);
  if (abs >= 10000000) return `\u20B9${(n / 10000000).toFixed(2)}Cr`;
  if (abs >= 100000) return `\u20B9${(n / 100000).toFixed(1)}L`;
  return `\u20B9${n.toLocaleString("en-IN")}`;
};
const pctStr = (n) => (n == null || isNaN(n) ? "\u2014" : `${n >= 0 ? "+" : ""}${n.toFixed(1)}%`);
const fmtPctPoint = (n) => (n == null || isNaN(n) ? "\u2014" : `${n.toFixed(1)}%`);

const MONTH_RANGE = months.length > 1 ? `${months[0]}\u2013${months[months.length - 1]}` : months[0];
const FOOTER_LABEL = `${COMPANY_NAME} \u00B7 Investor Update \u00B7 ${last.month}`;

// ============================================================
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3 x 7.5
const PW = 13.33, PH = 7.5;

function bgSlide() {
  const s = pres.addSlide();
  s.background = { color: INK };
  return s;
}

function eyebrow(slide, text, x = 0.6, y = 0.45) {
  slide.addText(text.toUpperCase(), {
    x, y, w: 8, h: 0.3, fontFace: FONT, fontSize: 11, color: TEAL, bold: true, charSpacing: 2,
  });
}

function footer(slide, pageLabel) {
  slide.addText(FOOTER_LABEL, {
    x: 0.6, y: PH - 0.5, w: 8, h: 0.3, fontFace: FONT, fontSize: 9, color: MUTE,
  });
  slide.addText(pageLabel, {
    x: PW - 3.6, y: PH - 0.5, w: 3, h: 0.3, fontFace: FONT, fontSize: 9, color: MUTE, align: "right",
  });
}

// ---------- Slide 1: Title ----------
{
  const s = bgSlide();
  eyebrow(s, "Investor-ready MIS", 0.9, 2.55);
  s.addText(COMPANY_NAME, {
    x: 0.9, y: 2.9, w: 11.5, h: 1.1, fontFace: FONT, fontSize: 40, bold: true, color: TEXT,
  });
  s.addText(`Monthly Investor Update \u2014 ${last.month}`, {
    x: 0.9, y: 3.95, w: 10, h: 0.5, fontFace: FONT, fontSize: 18, color: MUTE,
  });
  s.addText(`Prepared from monthly management accounts \u00B7 ${MONTH_RANGE}`, {
    x: 0.9, y: PH - 0.7, w: 10, h: 0.35, fontFace: FONT, fontSize: 11, color: MUTE,
  });
}

// ---------- Slide 2: Headline metrics ----------
{
  const s = bgSlide();
  eyebrow(s, "Headline metrics");
  s.addText(`${last.month} at a glance`, { x: 0.6, y: 0.75, w: 10, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });

  const cards = [
    { label: "Revenue", value: fmtINR(last.revenue), sub: (prev ? pctStr(revGrowth) + " MoM" : "1st month on record"), accent: revGrowth >= 0 ? TEAL : CORAL },
    { label: "Gross Margin", value: fmtPctPoint(last.grossMargin), sub: prev ? `prev ${fmtPctPoint(prev.grossMargin)}` : "", accent: MUTE },
    { label: "EBITDA", value: fmtINR(last.ebitda), sub: `${fmtPctPoint(last.ebitdaMargin)} margin`, accent: last.ebitda >= 0 ? TEAL : CORAL },
    { label: "Monthly Burn", value: fmtINR(last.burn), sub: "cash out this month", accent: AMBER },
    { label: "Runway", value: runwayMonths != null ? `${runwayMonths.toFixed(1)} months` : "\u2014", sub: last.closingCash != null ? `${fmtINR(last.closingCash)} cash` : "no cash data", accent: (runwayMonths != null && runwayMonths < 6) ? CORAL : TEAL },
    { label: "Headcount", value: last.headcount != null ? String(last.headcount) : "\u2014", sub: last.headcount ? `${fmtINR(last.revenue / last.headcount)}/head` : "", accent: MUTE },
  ];

  const cols = 3, rows = 2;
  const gap = 0.35;
  const cardW = (PW - 1.2 - gap * (cols - 1)) / cols;
  const cardH = 1.75;
  const startY = 1.7;

  cards.forEach((c, i) => {
    const col = i % cols, row = Math.floor(i / cols);
    const x = 0.6 + col * (cardW + gap);
    const y = startY + row * (cardH + gap);
    s.addShape("roundRect", { x, y, w: cardW, h: cardH, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
    s.addText(c.label.toUpperCase(), { x: x + 0.25, y: y + 0.18, w: cardW - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, charSpacing: 1, margin: 0 });
    s.addText(c.value, { x: x + 0.25, y: y + 0.5, w: cardW - 0.5, h: 0.6, fontFace: FONT, fontSize: 24, bold: true, color: TEXT, margin: 0 });
    s.addText(c.sub, { x: x + 0.25, y: y + 1.12, w: cardW - 0.5, h: 0.35, fontFace: FONT, fontSize: 11, color: c.accent, margin: 0 });
  });

  footer(s, "2 / 6");
}

// ---------- Slide 3: Revenue & EBITDA trend ----------
{
  const s = bgSlide();
  eyebrow(s, "Revenue & profitability");
  s.addText("Revenue and EBITDA trend", { x: 0.6, y: 0.75, w: 10, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });

  s.addChart(
    "line",
    [
      { name: "Revenue", labels: months, values: withCalc.map((m) => m.revenue) },
      { name: "EBITDA", labels: months, values: withCalc.map((m) => m.ebitda) },
    ],
    {
      x: 0.6, y: 1.7, w: 8.1, h: 5.0,
      showTitle: false,
      showLegend: true, legendPos: "b", legendColor: MUTE, legendFontSize: 11,
      chartColors: [TEAL, AMBER],
      lineSize: 2.5,
      lineDataSymbol: "circle", lineDataSymbolSize: 6,
      catAxisLabelColor: MUTE, catAxisLabelFontSize: 11, catAxisLineColor: BORDER,
      valAxisLabelColor: MUTE, valAxisLabelFontSize: 10,
      valAxisLabelFormatCode: "#,##0,,\"L\"",
      valGridLine: { color: BORDER, size: 1 },
      catGridLine: { style: "none" },
      chartArea: { fill: { color: PANEL } },
      plotArea: { fill: { color: PANEL } },
    }
  );

  // Side callouts
  const sx = 9.0, sw = 3.7;
  s.addShape("roundRect", { x: sx, y: 1.7, w: sw, h: 1.5, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText("REVENUE GROWTH (MoM)", { x: sx + 0.25, y: 1.9, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText(pctStr(revGrowth), { x: sx + 0.25, y: 2.2, w: sw - 0.5, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: revGrowth >= 0 ? TEAL : CORAL, margin: 0 });

  s.addShape("roundRect", { x: sx, y: 3.4, w: sw, h: 1.5, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText("GROSS MARGIN", { x: sx + 0.25, y: 3.6, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText(fmtPctPoint(last.grossMargin), { x: sx + 0.25, y: 3.9, w: sw - 0.5, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: TEXT, margin: 0 });

  s.addShape("roundRect", { x: sx, y: 5.1, w: sw, h: 1.5, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText("EBITDA MARGIN", { x: sx + 0.25, y: 5.3, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText(fmtPctPoint(last.ebitdaMargin), { x: sx + 0.25, y: 5.6, w: sw - 0.5, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: TEXT, margin: 0 });

  footer(s, "3 / 6");
}

// ---------- Slide 4: Cash & runway ----------
{
  const s = bgSlide();
  eyebrow(s, "Cash & runway");
  s.addText("Cash position", { x: 0.6, y: 0.75, w: 10, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });

  s.addChart(
    "line",
    [{ name: "Closing cash", labels: months, values: withCalc.map((m) => m.closingCash) }],
    {
      x: 0.6, y: 1.7, w: 8.1, h: 5.0,
      showTitle: false, showLegend: false,
      chartColors: [CORAL],
      lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 6,
      catAxisLabelColor: MUTE, catAxisLabelFontSize: 11, catAxisLineColor: BORDER,
      valAxisLabelColor: MUTE, valAxisLabelFontSize: 10,
      valAxisLabelFormatCode: "#,##0,,\"L\"",
      valGridLine: { color: BORDER, size: 1 },
      catGridLine: { style: "none" },
      chartArea: { fill: { color: PANEL } },
      plotArea: { fill: { color: PANEL } },
    }
  );

  const sx = 9.0, sw = 3.7;
  s.addShape("roundRect", { x: sx, y: 1.7, w: sw, h: 1.6, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText("MONTHLY BURN", { x: sx + 0.25, y: 1.92, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText(fmtINR(last.burn), { x: sx + 0.25, y: 2.25, w: sw - 0.5, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: AMBER, margin: 0 });

  s.addShape("roundRect", { x: sx, y: 3.5, w: sw, h: 1.6, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText("RUNWAY AT CURRENT BURN", { x: sx + 0.25, y: 3.72, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText((runwayMonths != null ? `${runwayMonths.toFixed(1)} months` : "\u2014"), { x: sx + 0.25, y: 4.05, w: sw - 0.5, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: (runwayMonths != null && runwayMonths < 6) ? CORAL : TEAL, margin: 0 });

  s.addShape("roundRect", { x: sx, y: 5.3, w: sw, h: 1.3, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  s.addText(`CLOSING CASH (${last.month.toUpperCase()})`, { x: sx + 0.25, y: 5.5, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
  s.addText(fmtINR(last.closingCash), { x: sx + 0.25, y: 5.8, w: sw - 0.5, h: 0.5, fontFace: FONT, fontSize: 20, bold: true, color: TEXT, margin: 0 });

  footer(s, "4 / 6");
}

// ---------- Slide 5: Opex breakdown ----------
{
  const s = bgSlide();
  eyebrow(s, "Cost structure");
  s.addText(`Opex breakdown \u2014 ${last.month}`, { x: 0.6, y: 0.75, w: 10, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });

  if (opexBreakup.length === 0) {
    s.addText("No opex line items with data for this month yet.", {
      x: 0.6, y: 3.2, w: 10, h: 0.5, fontFace: FONT, fontSize: 14, color: MUTE,
    });
  } else {
    s.addChart(
      "pie",
      [{ name: "Opex", labels: opexBreakup.map((o) => o.name), values: opexBreakup.map((o) => o.value) }],
      {
        x: 0.6, y: 1.6, w: 6.4, h: 5.2,
        showTitle: false,
        showLegend: false,
        showValue: false,
        dataLabelColor: TEXT, dataLabelFontSize: 11,
        chartColors: OPEX_COLORS,
        chartArea: { fill: { color: INK } },
        plotArea: { fill: { color: INK } },
      }
    );

    const total = opexBreakup.reduce((a, b) => a + b.value, 0);
    let ly = 1.8;
    opexBreakup.slice(0, 8).forEach((o, i) => {
      const share = total ? (o.value / total) * 100 : 0;
      s.addShape("rect", { x: 7.4, y: ly + 0.06, w: 0.18, h: 0.18, fill: { color: OPEX_COLORS[i % OPEX_COLORS.length] }, line: { type: "none" } });
      s.addText(o.name, { x: 7.7, y: ly, w: 3.0, h: 0.3, fontFace: FONT, fontSize: 12, color: TEXT, margin: 0 });
      s.addText(`${fmtINR(o.value)}  (${share.toFixed(0)}%)`, { x: 10.7, y: ly, w: 2.0, h: 0.3, fontFace: FONT, fontSize: 11, color: MUTE, margin: 0, align: "right" });
      ly += 0.55;
    });
  }

  footer(s, "5 / 6");
}

// ---------- Slide 6: Variance commentary ----------
if (!prev) {
  const s = bgSlide();
  eyebrow(s, "Month-over-month");
  s.addText("Variance commentary", { x: 0.6, y: 0.75, w: 11, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });
  s.addText("Only one month of data uploaded so far \u2014 variance commentary will appear once a second month is added.", {
    x: 0.6, y: 2.2, w: 9, h: 0.6, fontFace: FONT, fontSize: 14, color: MUTE,
  });
  footer(s, "6 / 6");
} else {
  const s = bgSlide();
  eyebrow(s, "Month-over-month");
  s.addText(`Variance commentary \u2014 ${last.month} vs ${prev.month}`, { x: 0.6, y: 0.75, w: 11, h: 0.55, fontFace: FONT, fontSize: 26, bold: true, color: TEXT });

  const rows = [
    { label: "Revenue", cur: last.revenue, prevV: prev.revenue },
    { label: "COGS", cur: last.cogs, prevV: prev.cogs },
    { label: "Opex", cur: last.opex, prevV: prev.opex },
    { label: "EBITDA", cur: last.ebitda, prevV: prev.ebitda },
    { label: "Closing cash", cur: last.closingCash, prevV: prev.closingCash },
  ];

  const tableRows = [
    [
      { text: "Line item", options: { bold: true, color: MUTE, fontSize: 12 } },
      { text: prev.month, options: { bold: true, color: MUTE, fontSize: 12, align: "right" } },
      { text: last.month, options: { bold: true, color: MUTE, fontSize: 12, align: "right" } },
      { text: "\u0394%", options: { bold: true, color: MUTE, fontSize: 12, align: "right" } },
    ],
  ];
  rows.forEach((r) => {
    const validPair = r.cur != null && r.prevV != null && r.prevV !== 0;
    const delta = validPair ? ((r.cur - r.prevV) / Math.abs(r.prevV)) * 100 : null;
    const flagged = delta != null && Math.abs(delta) >= 10;
    tableRows.push([
      { text: r.label, options: { color: TEXT, fontSize: 13 } },
      { text: fmtINR(r.prevV), options: { color: MUTE, fontSize: 13, align: "right" } },
      { text: fmtINR(r.cur), options: { color: TEXT, fontSize: 13, align: "right" } },
      { text: pctStr(delta) + (flagged ? "  \u25CF" : ""), options: { color: flagged ? (delta >= 0 ? TEAL : CORAL) : MUTE, bold: flagged, fontSize: 13, align: "right" } },
    ]);
  });

  s.addTable(tableRows, {
    x: 0.6, y: 1.7, w: 8.1,
    colW: [3.2, 1.65, 1.65, 1.6],
    fill: { color: PANEL },
    border: { type: "solid", color: BORDER, pt: 0.5 },
    autoPage: false,
    valign: "middle",
    rowH: 0.55,
  });

  // Narrative callout
  const withDelta = rows
    .filter((r) => r.cur != null && r.prevV != null && r.prevV !== 0)
    .map((r) => ({ ...r, delta: ((r.cur - r.prevV) / Math.abs(r.prevV)) * 100 }));
  const biggest = withDelta.sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta))[0];

  const sx = 9.0, sw = 3.7;
  s.addShape("roundRect", { x: sx, y: 1.7, w: sw, h: 3.4, rectRadius: 0.08, fill: { color: PANEL }, line: { color: BORDER, width: 1 } });
  if (biggest) {
    s.addText("BIGGEST MOVER", { x: sx + 0.25, y: 1.95, w: sw - 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: MUTE, bold: true, margin: 0 });
    s.addText(biggest.label, { x: sx + 0.25, y: 2.3, w: sw - 0.5, h: 0.5, fontFace: FONT, fontSize: 20, bold: true, color: TEXT, margin: 0 });
    s.addText(pctStr(biggest.delta) + " month-over-month", {
      x: sx + 0.25, y: 2.85, w: sw - 0.5, h: 0.4, fontFace: FONT, fontSize: 13,
      color: biggest.delta >= 0 ? TEAL : CORAL, margin: 0,
    });
  } else {
    s.addText("No comparable line items with data in both months yet.", {
      x: sx + 0.25, y: 1.95, w: sw - 0.5, h: 0.8, fontFace: FONT, fontSize: 12.5, color: MUTE, margin: 0,
    });
  }
  s.addText("Items moving more than 10% month-over-month are flagged automatically for investor commentary.", {
    x: sx + 0.25, y: 3.5, w: sw - 0.5, h: 1.3, fontFace: FONT, fontSize: 11.5, color: MUTE, margin: 0,
  });

  footer(s, "6 / 6");
}

const buffer = await pres.write({ outputType: "nodebuffer" });
return buffer;

} // end buildDeck

module.exports = { buildDeck };
