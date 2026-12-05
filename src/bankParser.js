// Reads KCB, Equity and Co-op statements (SheetJS workbooks).
import * as XLSX from "xlsx";

const clean = (v) => String(v ?? "").toLowerCase().replace(/\s+/g, " ").trim();

const COLUMNS = {
  narration: ["transaction details", "narrative", "narration"],
  credit: ["money in", "credit", "credit amount"],
  house: ["house"],
  date: ["value", "value date"],
};

// M-PESA style code: 10 characters, starts with a letter, contains a digit.
export function extractCodes(text) {
  const found = String(text ?? "").toUpperCase().match(/\b[A-Z](?=[A-Z0-9]*\d)[A-Z0-9]{9}\b/g);
  return [...new Set(found ?? [])];
}

function toNumber(v) {
  if (typeof v === "number") return v;
  return Number(String(v ?? "").replace(/,/g, "").trim()) || 0;
}

// The header row is not row 1 in these files, so search for it.
function findHeader(rows) {
  for (let i = 0; i < Math.min(rows.length, 30); i++) {
    const cells = Array.from(rows[i] ?? [], clean);
    const col = {};
    for (const [key, names] of Object.entries(COLUMNS)) {
      col[key] = cells.findIndex((c) => names.includes(c));
    }
    if (col.narration >= 0 && col.credit >= 0) return { index: i, col };
  }
  return null;
}

export function parseBankWorkbook(workbook, bankName) {
  const entries = [];
  let headerFound = false;

  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
      header: 1,
      raw: true,
      defval: "",
    });
    const header = findHeader(rows);
    if (!header) continue;
    headerFound = true;
    const { col } = header;

    for (const row of rows.slice(header.index + 1)) {
      const amount = toNumber(row[col.credit]);
      if (amount <= 0) continue; // only money received
      const narration = String(row[col.narration] ?? "");
      entries.push({
        bank: bankName,
        codes: extractCodes(narration),
        amount,
        narration,
        house: col.house >= 0 ? String(row[col.house] ?? "").trim() : "",
        date: col.date >= 0 ? row[col.date] : "",
      });
    }
  }

  if (!headerFound) {
    throw new Error(`${bankName}: could not find the narration and credit columns`);
  }
  return entries;
}