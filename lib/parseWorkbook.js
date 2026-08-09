const XLSX = require("xlsx");

const CATEGORY_NAMES = ["Revenue", "COGS", "Opex", "Cash", "Other", "Summary"];
const MONTHS_ORDER = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

/**
 * Parses a filled "MIS Input" workbook (as a Buffer) into structured monthly data.
 * Throws an Error with a user-facing message if the file doesn't match the expected structure.
 */
function parseWorkbook(buffer) {
  const workbook = XLSX.read(buffer, { type: "buffer" });
  const sheetName = workbook.SheetNames.find((n) => n.toLowerCase().includes("mis input")) || workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true });

  let headerRowIdx = -1, monthStartCol = -1;
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const row = rows[i] || [];
    const idx = row.findIndex((c) => typeof c === "string" && c.trim() === "Jan");
    if (idx !== -1) { headerRowIdx = i; monthStartCol = idx; break; }
  }
  if (headerRowIdx === -1) {
    throw new Error("Couldn't find the month header row (expected a 'Jan' column). Make sure you're using the MIS Input template.");
  }

  const headerRow = rows[headerRowIdx];
  const monthCols = [];
  for (let c = monthStartCol; c < headerRow.length; c++) {
    const label = headerRow[c];
    if (typeof label === "string" && MONTHS_ORDER.includes(label.trim())) {
      monthCols.push({ col: c, month: label.trim() });
    }
  }

  const lineItems = [];
  let currentCategory = null;

  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const colA = row[0] != null ? String(row[0]).trim() : "";
    const colB = row[1] != null ? String(row[1]).trim() : "";

    if (CATEGORY_NAMES.includes(colA)) { currentCategory = colA; continue; }
    if (!currentCategory || currentCategory === "Summary") continue;
    if (!colB) continue;
    if (colB.startsWith("Total ")) continue;
    if (colB.startsWith("+ Add")) {
      const hasData = monthCols.some(({ col }) => typeof row[col] === "number");
      if (!hasData) continue;
    }

    const values = {};
    monthCols.forEach(({ col, month }) => {
      const v = row[col];
      values[month] = typeof v === "number" ? v : null;
    });
    lineItems.push({ category: currentCategory, label: colB, values });
  }

  if (lineItems.length === 0) {
    throw new Error("No data rows found. Fill in the fixed line items or add custom rows with numbers.");
  }

  const activeMonths = monthCols
    .map(({ month }) => month)
    .filter((m) => lineItems.some((li) => ["Revenue", "COGS", "Opex"].includes(li.category) && typeof li.values[m] === "number"));

  if (activeMonths.length === 0) {
    throw new Error("No months with Revenue, COGS, or Opex data were found.");
  }

  const sumCategory = (cat, month) =>
    lineItems.filter((li) => li.category === cat).reduce((s, li) => s + (li.values[month] || 0), 0);

  const findByLabel = (cat, keyword, month) => {
    const item = lineItems.find((li) => li.category === cat && li.label.toLowerCase().includes(keyword));
    return item ? item.values[month] : null;
  };

  const monthly = activeMonths.map((m) => ({
    month: m,
    revenue: sumCategory("Revenue", m),
    cogs: sumCategory("COGS", m),
    opex: sumCategory("Opex", m),
    openingCash: findByLabel("Cash", "opening", m),
    closingCash: findByLabel("Cash", "closing", m),
    headcount: findByLabel("Other", "headcount", m),
  }));

  const lastMonth = activeMonths[activeMonths.length - 1];
  const opexBreakup = lineItems
    .filter((li) => li.category === "Opex" && typeof li.values[lastMonth] === "number" && li.values[lastMonth] > 0)
    .map((li) => ({ name: li.label, value: li.values[lastMonth] }))
    .sort((a, b) => b.value - a.value);

  let companyName = "Your Company";
  for (let i = 0; i < headerRowIdx; i++) {
    const row = rows[i] || [];
    if (typeof row[0] === "string" && row[0].toLowerCase().includes("company")) {
      companyName = row[2] || row[1] || companyName;
      break;
    }
  }

  return { monthly, opexBreakup, companyName: String(companyName), sheetUsed: sheetName };
}

module.exports = { parseWorkbook };
