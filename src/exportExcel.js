import ExcelJS from "exceljs";

const COLUMNS = [
  ["Bank ID matched", 30, "FF1D4ED8", "FFDBEAFE", (r) => r.matched],
  ["Bank amount", 14, "FF15803D", "FFDCFCE7", (r) => r.bankAmount],
  ["Pending balance", 16, "FFC2410C", "FFFFEDD5", (r) => r.pending],
  ["Note", 44, "FF7E22CE", "FFF3E8FF", (r) => r.note],
  ["House", 18, "FF0F766E", "FFCCFBF1", (r) => r.house],
];
const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });

// Opens the original report and adds the five columns, so its layout is kept.
export async function buildWorkbook(buffer, properties, rows) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  for (const p of properties) {
    const ws = wb.getWorksheet(p.sheet);
    const start = ws.columnCount + 1;
    COLUMNS.forEach(([title, width, dark, light, value], i) => {
      const col = start + i;
      ws.getColumn(col).width = width;
      const head = ws.getCell(p.headerRow, col);
      head.value = title;
      head.style = { fill: fill(dark), font: { bold: true, color: { argb: "FFFFFFFF" } } };
      for (const r of rows.filter((x) => x.propertyId === p.id && x.row)) {
        const cell = ws.getCell(r.row, col);
        cell.value = value(r);
        cell.style = { fill: fill(light), numFmt: typeof cell.value === "number" ? "#,##0;[Red]-#,##0" : "General" };
      }
    });
  }
  return wb.xlsx.writeBuffer();
}

export async function downloadReports(files, properties, rows) {
  for (const file of files) {
    const mine = properties.filter((p) => p.fileName === file.name);
    if (!mine.length) continue;
    const out = await buildWorkbook(await file.arrayBuffer(), mine, rows);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([out]));
    a.download = file.name.replace(/\.xlsx$/i, "") + " reconciliation.xlsx";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
}