// import { useState } from "react";
// import * as XLSX from "xlsx";
// import FilePicker from "./FilePicker.jsx";

// // Returns true if the row has a non-zero amount in a "credit" column
// const hasCreditAmount = (row) => {
//   // Find the credit column regardless of exact header spelling/case
//   const creditKey = Object.keys(row).find((k) =>
//     k.trim().toLowerCase().includes("credit")
//   );
//   if (!creditKey) return false;

//   const raw = row[creditKey];
//   if (raw === undefined || raw === null || String(raw).trim() === "") return false;

//   // Handles numbers and strings like "1,200.50"
//   const num = Number(String(raw).replace(/[^0-9.-]/g, ""));
//   return !isNaN(num) && num !== 0;
// };

// export default function App() {
//   const [bankFiles, setBankFiles] = useState([]);
//   const [reportFiles, setReportFiles] = useState([]);
//   const [isProcessing, setIsProcessing] = useState(false);
//   const [reconciledData, setReconciledData] = useState(null);

//   // Helper to read any Excel file into JSON objects
//   const readExcelFile = (file) => {
//     return new Promise((resolve, reject) => {
//       const reader = new FileReader();
//       reader.onload = (e) => {
//         try {
//           const data = new Uint8Array(e.target.result);
//           const workbook = XLSX.read(data, { type: "array" });
//           const sheetName = workbook.SheetNames[0];
//           const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
//           resolve({ fileName: file.name, rows });
//         } catch (err) {
//           reject(err);
//         }
//       };
//       reader.onerror = (error) => reject(error);
//       reader.readAsArrayBuffer(file);
//     });
//   };

//   // Main processing handler
//   const handleReconcile = async () => {
//     if (bankFiles.length === 0 || reportFiles.length === 0) {
//       alert("Please select at least one bank statement and one system report.");
//       return;
//     }

//     setIsProcessing(true);

//     try {
//       // 1. Process all System Reports (Excel) - File name = Apartment name
//       const reportPromises = reportFiles.map((file) => readExcelFile(file));
//       const parsedReports = await Promise.all(reportPromises);

//       // 2. Process all Bank Statements (Excel)
//       const bankPromises = bankFiles.map((file) => readExcelFile(file));
//       const rawBankData = await Promise.all(bankPromises);

//       // Remove every row that has a credit amount (keep debits only)
//       const parsedBankData = rawBankData.map((fileObj) => ({
//         ...fileObj,
//         rows: fileObj.rows.filter((row) => !hasCreditAmount(row)),
//       }));

//       console.log("Parsed Reports (Apartments):", parsedReports);
//       console.log("Parsed Bank Statements (credits removed):", parsedBankData);

//       setReconciledData({
//         reports: parsedReports,
//         bankData: parsedBankData,
//       });

//       alert("All Excel files successfully processed locally!");
//     } catch (error) {
//       console.error("Error processing Excel files:", error);
//       alert("An error occurred while reading the files.");
//     } finally {
//       setIsProcessing(false);
//     }
//   };

//   return (
//     <main className="mx-auto max-w-[1248px] px-4 pt-6 text-white">
//       <h1 className="text-[26px] font-bold leading-tight">
//         Bank statement reconciler
//       </h1>
//       <p className="mt-1 max-w-[600px] text-[15px] leading-[21px] text-[#9fb0c3]">
//         Select one or more bank statements (Excel) and one or more system
//         reports (Excel). Hold Ctrl or Shift to pick several files. Reports are
//         joined into one sheet, each starting with the apartment (file) name in
//         red, with new columns added. Nothing leaves this computer.
//       </p>

//       <div className="mt-5 grid grid-cols-1 gap-3 md:grid-cols-2">
//         <FilePicker
//           title="Bank statements (Excel)"
//           hint={`${bankFiles.length} file(s) selected`}
//           accept=".xlsx,.xls,.csv"
//           onChange={setBankFiles}
//         />
//         <FilePicker
//           title="System reports (Excel .xlsx)"
//           hint={`${reportFiles.length} file(s) selected (File name = Apartment name)`}
//           accept=".xlsx,.xls"
//           onChange={setReportFiles}
//         />
//       </div>

//       {/* Action Button */}
//       <div className="mt-6">
//         <button
//           onClick={handleReconcile}
//           disabled={isProcessing}
//           className="rounded-lg bg-blue-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-blue-500 disabled:opacity-50"
//         >
//           {isProcessing ? "Processing locally..." : "Run Reconciliation"}
//         </button>
//       </div>

//       {/* Preview results */}
//       {reconciledData && (
//         <div className="mt-8 rounded-lg bg-[#11161d] p-4 border border-[#2f3d4b]">
//           <h2 className="font-semibold text-lg text-emerald-400">Reconciliation Ready</h2>
//           <p className="text-sm text-[#8da2b8] mt-1">
//             Successfully loaded {reconciledData.reports.length} report(s) and {reconciledData.bankData.length} bank statement(s). Check the console for the parsed JSON rows.
//           </p>
//         </div>
//       )}
//     </main>
//   );
// }

import { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import FilePicker from "./FilePicker.jsx";
import { parseBankWorkbook } from "./bankParser.js";
import { detectBank, parseReport, reconcile, fmt } from "./reconcile.js";
import { downloadReports } from "./exportExcel.js";

const STATUS = [
  ["matched", "Matched", "bg-emerald-950 text-emerald-300"],
  ["bank", "In bank only", "bg-red-950 text-red-300"],
  ["system", "In system only", "bg-red-950 text-red-300"],
  ["differs", "Amount differs", "bg-amber-950 text-amber-300"],
  ["review", "Needs review", "bg-purple-950 text-purple-300"],
  ["duplicate", "Duplicate code", "bg-orange-950 text-orange-300"],
  ["nohouse", "No house number", "bg-orange-950 text-orange-300"],
];
const LABELS = { ...Object.fromEntries(STATUS.map(([k, l, c]) => [k, [l, c]])), nopayment: ["No payment", "bg-sky-950 text-sky-300"] };
const is = (r, key) => key === "all" || (key === "nohouse" ? r.noHouse : r.status === key);
const readBook = async (file) => XLSX.read(await file.arrayBuffer(), { type: "array" });

export default function App() {
  const [reportFiles, setReportFiles] = useState([]);
  const [properties, setProperties] = useState([]);
  const [banks, setBanks] = useState([]); // { name, bank, entries }
  const [filter, setFilter] = useState("all");
  const [onlyMine, setOnlyMine] = useState(true);
  const [error, setError] = useState("");

  const addReports = async (files) => {
    setError("");
    for (const file of files) {
      try {
        const found = parseReport(await readBook(file), file.name);
        if (!found.length) throw new Error("no sheet has RECEIPT, PAYMENT and AMOUNT DUE columns");
        setReportFiles((old) => [...old.filter((f) => f.name !== file.name), file]);
        setProperties((old) => [...old.filter((p) => p.fileName !== file.name), ...found]);
      } catch (e) {
        setError(`${file.name}: ${e.message}`);
      }
    }
  };

  const addBanks = async (files) => {
    setError("");
    for (const file of files) {
      try {
        const bank = detectBank(file.name);
        const entries = parseBankWorkbook(await readBook(file), bank);
        setBanks((old) => [...old.filter((b) => b.name !== file.name), { name: file.name, bank, entries }]);
      } catch (e) {
        setError(`${file.name}: ${e.message}`);
      }
    }
  };

  const result = useMemo(
    () => (properties.length && banks.length ? reconcile(properties, banks.flatMap((b) => b.entries)) : null),
    [properties, banks]
  );
  const rows = result ? (onlyMine ? result.rows : [...result.rows, ...result.others]) : [];
  const count = (key) => rows.filter((r) => is(r, key)).length;
  const update = (id, change) => setProperties((old) => old.map((p) => (p.id === id ? { ...p, ...change } : p)));

  const download = async () => {
    try {
      await downloadReports(reportFiles, properties, result.rows.map((r) => ({ ...r })));
    } catch (e) {
      console.error(e);
      setError(`Could not create the Excel file: ${e.message}`);
    }
  };

  return (
    <main className="mx-auto max-w-[1248px] px-4 py-6 text-white">
      <h1 className="text-xl font-bold">Rent and bank reconciliation</h1>
      <p className="text-sm text-[#8da2b8]">
        Files are read in your browser and never uploaded. Every report sheet keeps its layout and gets five coloured columns.
      </p>

      <div className="mt-4 rounded-lg border border-[#2f3d4b] p-4">
        <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
          <FilePicker
            title="1. System reports" hint="Excel (.xlsx) files, one or many apartments per file" accept=".xlsx"
            items={properties.map((p) => `${p.fileName} › ${p.sheet}`)} onAdd={addReports}
            onClear={() => { setReportFiles([]); setProperties([]); }}
          />
          <FilePicker
            title="2. Bank statements" hint="Load all of them: KCB, Cooperative and Equity" accept=".xlsx,.xls"
            items={banks.map((b) => `${b.name} (${b.bank})`)} onAdd={addBanks} onClear={() => setBanks([])}
          />
        </div>
        <div className="mt-3 max-h-48 overflow-auto">
          {properties.map((p) => (
            <div key={p.id} className="mb-2 flex flex-wrap items-center gap-2 text-sm">
              <input value={p.name} onChange={(e) => update(p.id, { name: e.target.value })}
                className="rounded border border-[#2f3d4b] bg-transparent px-2 py-1" />
              <select value={p.bank} onChange={(e) => update(p.id, { bank: e.target.value })}
                className="rounded border border-[#2f3d4b] bg-[#11161d] px-2 py-1">
                <option value="">Search all banks</option>
                {[...new Set(banks.map((b) => b.bank))].map((b) => <option key={b} value={b}>{b} only</option>)}
              </select>
              <span className="text-[#8da2b8]">{p.tenants.length} tenants</span>
            </div>
          ))}
        </div>
      </div>

      {error && <p role="alert" className="mt-3 text-sm text-red-400">{error}</p>}

      {result && (
        <>
          <div className="mt-4 grid grid-cols-2 gap-2 md:grid-cols-7">
            {STATUS.map(([key, label, colour]) => (
              <div key={key} className={`rounded-lg p-3 ${colour}`}>
                <div className="text-2xl font-bold">{count(key)}</div>
                <div className="text-xs">{label}</div>
              </div>
            ))}
          </div>

          <label className="mt-3 flex items-center gap-2 text-sm">
            <input type="checkbox" checked={onlyMine} onChange={(e) => setOnlyMine(e.target.checked)} />
            Only compare properties found in the system report
            {onlyMine && <em className="text-[#8da2b8]">({result.hidden} bank payments from other properties hidden)</em>}
          </label>
          <button onClick={download} className="mt-3 rounded-lg bg-sky-500 px-4 py-2 text-sm font-semibold text-black">
            Download Excel report
          </button>

          <details className="mt-3 rounded-lg border border-[#2f3d4b] p-3 text-sm">
            <summary className="cursor-pointer font-semibold">Results by property</summary>
            {properties.map((p) => {
              const mine = rows.filter((r) => r.propertyId === p.id);
              return (
                <div key={p.id} className="mt-1">
                  <b>{p.name}</b>: {STATUS.map(([k, l]) => `${l} ${mine.filter((r) => is(r, k)).length}`).join(" · ")}
                </div>
              );
            })}
          </details>

          <div className="mt-3 flex flex-wrap gap-2">
            {[["all", "All"], ...STATUS].map(([key, label]) => (
              <button key={key} onClick={() => setFilter(key)}
                className={`rounded border border-[#2f3d4b] px-3 py-1 text-sm ${filter === key ? "bg-sky-500 text-black" : ""}`}>
                {label}
              </button>
            ))}
          </div>

          <div className="mt-3 overflow-x-auto rounded-lg border border-[#2f3d4b]">
            <table className="w-full text-left text-xs text-[#dbe4ee]">
              <thead className="text-[#8da2b8]">
                <tr>{["Property", "Status", "Unit / tenant / bank narration", "Receipt code", "Bank", "System", "Bank", "House", "Note"]
                  .map((h, i) => <th key={i} className="p-2">{h}</th>)}</tr>
              </thead>
              <tbody>
                {rows.filter((r) => is(r, filter)).map((r, i) => (
                  <tr key={i} className="border-t border-[#1f2a36] align-top">
                    <td className="p-2">{r.property}</td>
                    <td className="p-2"><span className={`rounded-full px-2 py-0.5 ${LABELS[r.status][1]}`}>{LABELS[r.status][0]}</span></td>
                    <td className="max-w-[240px] p-2">{r.label}</td>
                    <td className="max-w-[220px] break-words p-2">{r.codes}</td>
                    <td className="p-2">{r.bank || "-"}</td>
                    <td className="p-2 text-right">{fmt(r.system)}</td>
                    <td className="p-2 text-right">{fmt(r.bankAmount)}</td>
                    <td className="p-2">{r.house}</td>
                    <td className="p-2">{r.note}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </main>
  );
}