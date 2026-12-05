import * as XLSX from "xlsx";
import { extractCodes } from "./bankParser.js";

const text = (v) => String(v ?? "").trim();
const num = (v) => (typeof v === "number" ? v : Number(text(v).replace(/,/g, "")) || 0);
export const fmt = (n) => Math.round(n * 100) / 100 === 0 ? "0" : n.toLocaleString("en-US", { maximumFractionDigits: 2 });

export const detectBank = (fileName) =>
  /equity/i.test(fileName) ? "EQUITY" : /kcb/i.test(fileName) ? "KCB" : /co-?op/i.test(fileName) ? "COOP" : "BANK";

// One property per sheet that has RECEIPT, PAYMENT and AMOUNT DUE headers.
export function parseReport(workbook, fileName) {
  const properties = [];
  for (const sheet of workbook.SheetNames) {
    const ws = workbook.Sheets[sheet];
    if (!ws["!ref"]) continue;
    const range = XLSX.utils.decode_range(ws["!ref"]);
    range.s = { r: 0, c: 0 }; // keep row numbers identical to Excel
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", range });
    const h = rows.findIndex((r) => ["RECEIPT", "PAYMENT", "AMOUNT DUE"].every((n) => r.includes(n)));
    if (h < 0) continue;
    const at = (name) => rows[h].indexOf(name);
    const tenants = [];
    // The tenant table ends at the first row without a number in "#"; the rows below are summaries.
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i];
      if (typeof r[at("#")] !== "number") break;
      tenants.push({
        row: i + 1,
        name: text(r[at("Tenant Name")]),
        unit: text(r[at("Unit No")]),
        due: num(r[at("AMOUNT DUE")]),
        paid: num(r[at("PAYMENT")]),
        receipt: text(r[at("RECEIPT")]),
      });
    }
    const label = workbook.SheetNames.length > 1 ? sheet : fileName.replace(/\.xlsx?$/i, "");
    properties.push({ id: `${fileName}|${sheet}`, fileName, sheet, name: label, bank: "", headerRow: h + 1, tenants });
  }
  return properties;
}

// Account the money was paid into, used to tell which property a bank-only payment belongs to.
function accountKey(e) {
  const n = e.narration;
  let m;
  if ((m = n.match(/Transfer\s+(\d{7})/i))) return `${e.bank}:${m[1]}`;
  if ((m = n.match(/~(\d{6,7})#/))) return `${e.bank}:${m[1]}`;
  if ((m = n.match(/\b(\d{6})#\s*(\d{3})?/))) return `${e.bank}:${m[1]}#${m[2] ?? ""}`;
  return "";
}

// HOUSE column first, otherwise the house typed into the narration.
function houseOf(e) {
  if (e.house) return e.house;
  const m =
    e.narration.match(/Transfer\s+\d{7}\s*-\s*(.+?)\s+M-?PESA/i) ||
    e.narration.match(/~\d{6,7}#([^~]+)~/) ||
    e.narration.match(/\b\d{6}#\d{3}([A-Z0-9]+)/i);
  return m && /\d/.test(m[1]) ? m[1].trim() : ""; // a house number has a digit
}

const norm = (s) => s.toUpperCase().replace(/[^A-Z0-9]/g, "");

export function reconcile(properties, entries) {
  const byCode = new Map();
  for (const e of entries)
    for (const c of e.codes) byCode.set(c, [...(byCode.get(c) ?? []), e]);

  const reportCount = new Map();
  for (const p of properties)
    for (const t of p.tenants)
      for (const c of new Set(extractCodes(t.receipt))) reportCount.set(c, (reportCount.get(c) ?? 0) + 1);

  const used = new Set();
  const accounts = new Map(); // account -> property -> number of payments
  const rows = [];

  for (const p of properties) {
    for (const t of p.tenants) {
      const codes = extractCodes(t.receipt);
      const hits = [];
      for (const c of codes)
        for (const e of byCode.get(c) ?? [])
          if ((!p.bank || e.bank === p.bank) && !hits.some((h) => h.e === e)) hits.push({ c, e });

      for (const { e } of hits) {
        used.add(e);
        const key = accountKey(e);
        if (!key) continue;
        const counts = accounts.get(key) ?? new Map();
        counts.set(p, (counts.get(p) ?? 0) + 1);
        accounts.set(key, counts);
      }

      const bankAmount = hits.reduce((sum, h) => sum + h.e.amount, 0);
      const house = hits.map((h) => houseOf(h.e)).find(Boolean);
      let status = "system", note;
      if (codes.some((c) => reportCount.get(c) > 1)) {
        status = "duplicate";
        note = "Same receipt code used more than once in the report";
      } else if (hits.some((h) => byCode.get(h.c).length > 1)) {
        status = "duplicate";
        note = "Same code appears more than once in the bank statements";
      } else if (hits.length) {
        const same = Math.abs(bankAmount - t.paid) < 0.5;
        status = same ? "matched" : "differs";
        note = same ? "Matched" : `Amount differs: report ${fmt(t.paid)} vs bank ${fmt(bankAmount)}`;
      } else if (!t.receipt && !t.paid) {
        status = "nopayment";
        note = "No payment recorded";
      } else if (codes.length) {
        note = "No code found in any bank statement";
      } else if (/^U[A-Z0-9]{6,8}\b/i.test(t.receipt)) {
        note = "Receipt code looks incomplete";
      } else {
        note = "No receipt code in report";
      }

      rows.push({
        status, note, property: p.name, propertyId: p.id, row: t.row,
        label: `${t.unit} · ${t.name}`, unit: t.unit, paid: t.paid,
        codes: t.receipt, matched: hits.map((h) => `${h.c} (${h.e.bank})`).join(", "),
        bank: [...new Set(hits.map((h) => h.e.bank))].join(", "),
        system: t.due, bankAmount, pending: t.due - bankAmount,
        house: house || `${t.unit} (report)`,
      });
    }
  }

  // Possible match for a code that was not found: same amount and same house.
  for (const r of rows) {
    if (r.status !== "system" || !r.paid) continue;
    const e = entries.find((x) => !used.has(x) && Math.abs(x.amount - r.paid) < 0.5 &&
      norm(houseOf(x)) === norm(r.unit) &&
      (accounts.get(accountKey(x))?.keys() ?? [].values()).next().value?.id === r.propertyId);
    if (!e) continue;
    r.status = "review";
    r.note += `; Needs review: possible ${e.codes[0] ?? "payment"} (${e.bank}) KES ${fmt(e.amount)}, same amount and house agree`;
    used.add(e);
  }

  // Unclaimed bank payments into an account that belongs to a reported property.
  let hidden = 0;
  const others = [];
  for (const e of entries) {
    if (used.has(e)) continue;
    const owners = [...(accounts.get(accountKey(e)) ?? [])].sort((a, b) => b[1] - a[1]);
    const owner = owners[0] && owners[0][1] >= 2 ? owners[0][0] : null;
    const house = houseOf(e);
    const row = {
      status: "bank", property: owner?.name ?? "-", propertyId: owner?.id ?? "",
      label: e.narration, codes: e.codes.join(", "), bank: e.bank,
      system: 0, bankAmount: e.amount, house: house || "-", noHouse: !house,
      note: `In bank, not in any report${house ? "" : "; house number missing"}`,
    };
    if (owner) rows.push(row);
    else { hidden++; others.push(row); }
  }

  return { rows, others, hidden };
}