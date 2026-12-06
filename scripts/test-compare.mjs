// Tests for the compare_lists tool against the stand-in workbook.
//   node scripts/test-compare.mjs
import { createWorkbook } from "./lib/mock-excel.mjs";
import { compareRows, findColumn } from "../public/js/compare.js";

let bad = 0;
const ok = (cond, name, detail = "") => { console.log(`${cond ? "✓" : "✗"} ${name}${cond ? "" : "  " + detail}`); if (!cond) bad++; };

// Pure matching
ok(findColumn(["Ref", "Date", "Amount"], "amount") === 2, "finds a column by header, ignoring case");
ok(findColumn(["Ref", "Date", "Amount"], "C") === 2 && findColumn(["X", "Y"], "C", 1) === 1, "finds a column by letter, relative to the range");
ok(findColumn(["Ref"], "Nope") === -1, "unknown column → -1");
const pure = compareRows(
  [["A", 1], ["B", 2], ["C", 3], ["C", 3], [123, 5]],
  [["A", 1.001], ["B", 2.5], ["D", 4], ["D", 4], ["123", 5]],
  { lk: 0, rk: 0, fields: [{ name: "Amt", l: 1, r: 1 }] },
);
const types = pure.issues.map((x) => `${x.raw}:${x.type}`).join(",");
ok(types === "C:missing_right,D:missing_left,B:mismatch,C:duplicate_left,D:duplicate_right", "missing, mismatch and duplicates found in a stable order", types);
ok(!pure.issues.some((x) => x.raw === "A"), "differences within the tolerance are not reported");
ok(!pure.issues.some((x) => String(x.raw) === "123"), "number key 123 matches text key \"123\"");

// Tool on a workbook
const { Excel, api } = createWorkbook({
  active: "Ledger",
  sheets: {
    Ledger: [["Ref", "Date", "Amount"], ["T1", "2026-04-01", 100], ["T2", "2026-04-02", 200], ["T3", "2026-04-03", 300], ["T4", "2026-04-04", 400]],
    Bank: [["Ref", "Date", "Amount"], ["T1", "2026-04-01", 100], ["T2", "2026-04-02", 250], ["T4", "2026-04-04", 400], ["T4", "2026-04-04", 400], ["T9", "2026-04-09", 90]],
    Reconciliation: [["already here"]],
  },
});
globalThis.Excel = Excel;
const { runTool, undoSnapshots } = await import("../public/js/tools.js");

const undo = [];
const r = await runTool("compare_lists", { left: "Ledger!A:C", right: "Bank!A:C", key: "Ref", compare: ["Amount"] }, { undo });
ok(!r.error, "runs without error", JSON.stringify(r).slice(0, 300));
ok(r.report_sheet === "Reconciliation 2" && api.value("Reconciliation!A1") === "already here", "doesn't overwrite an existing sheet; picks a free name", r.report_sheet);
ok(r.discrepancies === 4, "4 discrepancies: T3 missing from Bank, T9 missing from Ledger, T2 amount, T4 duplicate", JSON.stringify(r.items));
const S = "Reconciliation 2";
const col = (c) => [2, 3, 4, 5].map((n) => api.value(`'${S}'!${c}${n}`));
ok(JSON.stringify(col("A")) === '["T3","T9","T2","T4"]', "report lists the refs", JSON.stringify(col("A")));
ok(JSON.stringify(col("B")) === '["Missing from Bank","Missing from Ledger","Amount differs","Duplicate in Bank (2×)"]', "plain-language issues", JSON.stringify(col("B")));
ok(api.value(`'${S}'!D4`) === 200 && api.value(`'${S}'!E4`) === 250 && api.value(`'${S}'!F4`) === 50, "mismatch row shows both amounts and the difference", JSON.stringify(api.values(`'${S}'!D4:F4`)));
ok(api.value(`'${S}'!D2`) === 300 && api.value(`'${S}'!E2`) === "", "missing row shows the amount from the side that has it");
const fE4 = String(api.raw(`'${S}'!E4`)?.f || "");
ok(fE4.includes(`IF('Bank'!$C$3="","",'Bank'!$C$3)`) && fE4.includes(`'Bank'!$A$3<>"T2"`), "amounts are live links to the matched cell (Bank!C3), checked against its key (Bank!A3)", fE4);

// Live: fix the bank amount, the difference follows
await runTool("write_range", { sheet: "Bank", address: "C3", values: [[200]] }, { undo: [] });
ok(api.value(`'${S}'!F4`) === 0, "difference updates when the source changes", String(api.value(`'${S}'!F4`)));

// Default compare columns (all shared headers) and labels
const r2 = await runTool("compare_lists", { left: "Ledger!A1:C5", right: "Bank!A1:C6", output_sheet: "Check", left_label: "Books" }, { undo: [] });
ok(r2.report_sheet === "Check" && r2.compared.fields.join() === "Date,Amount", "compares every shared column by default", JSON.stringify(r2.compared));
ok(api.value("Check!B2") === "Missing from Bank" && api.value("Check!D1") === "Books value", "labels name the lists", JSON.stringify(api.values("Check!A1:F2")));

// A range that stops before the end of the list is extended (Bank has 6 rows; the guess covers 5)
const r3 = await runTool("compare_lists", { left: "Ledger!A1:C5", right: "Bank!A1:C5", compare: ["Amount"], output_sheet: "Short" }, { undo: [] });
ok(r3.items?.some((x) => x[0] === "T9") && /A1:C6/.test(String(r3.ranges_extended)), "a short range is extended to the end of the list, and the result says so", JSON.stringify(r3).slice(0, 400));

// Keys match like Excel (case, spaces, number vs text), and the report links agree with the matching
{
  const { Excel: E2, api: a2 } = createWorkbook({
    sheets: {
      Books: [["Ref", "Amount"], [123, 10], ["t1 ", 20]],
      Bank: [["Ref", "Amount"], ["123", 15], ["T1", 20]],
    },
  });
  globalThis.Excel = E2;
  const r4 = await runTool("compare_lists", { left: "Books!A:B", right: "Bank!A:B", key: "Ref" }, { undo: [] });
  ok(r4.discrepancies === 1 && r4.items[0][1] === "Amount differs", "123 = \"123\" and \"t1 \" = \"T1\": only the real amount difference is reported", JSON.stringify(r4.items));
  const R = r4.report_sheet;
  ok(a2.value(`'${R}'!D2`) === 10 && a2.value(`'${R}'!E2`) === 15 && a2.value(`'${R}'!F2`) === 5, "the report shows both matched amounts and the difference, even when the key types differ", JSON.stringify(a2.values(`'${R}'!A2:F2`)));
  globalThis.Excel = Excel;
}
{
  const { Excel: E3, api: a3 } = createWorkbook({ sheets: { A: [["Ref", "Amount"], ["'=X-1", 1]], B: [["Ref", "Amount"], ["Z", 1]] } });
  globalThis.Excel = E3;
  const r5 = await runTool("compare_lists", { left: "A!A:B", right: "B!A:B" }, { undo: [] });
  const keys = [2, 3].map((n) => a3.raw(`'${r5.report_sheet}'!A${n}`));
  ok(keys.some((k) => k?.v === "=X-1" && !k?.f), "a text key starting with = stays text in the report", JSON.stringify(keys));
  globalThis.Excel = Excel;
}

// Sorting a source list after the report: a link whose row moved says so instead of showing another row's amount
{
  const { Excel: E4, api: a4 } = createWorkbook({
    sheets: {
      Books: [["Ref", "Amount"], ["A", 10], ["B", 20], ["C", 30]],
      Bank: [["Ref", "Amount"], ["A", 10], ["B", 25], ["C", 35], ["D", 5]],
    },
  });
  globalThis.Excel = E4;
  const r6 = await runTool("compare_lists", { left: "Books!A:B", right: "Bank!A:B", key: "Ref" }, { undo: [] });
  const rows = () => JSON.stringify(a4.values(`'${r6.report_sheet}'!A2:F4`));
  ok(rows() === '[["D","Missing from Books","Amount","",5,""],["B","Amount differs","Amount",20,25,5],["C","Amount differs","Amount",30,35,5]]', "a fresh report shows every value and flags nothing", rows());
  // Largest amount first: Bank becomes C, B, A, D. B and D stay in their rows; C moves from row 4 to row 2.
  await runTool("sort_range", { sheet: "Bank", address: "A1:B5", keys: [{ column: 1, ascending: false }] }, { undo: [] });
  ok(rows() === '[["D","Missing from Books","Amount","",5,""],["B","Amount differs","Amount",20,25,5],["C","Amount differs","Amount",30,"Row moved: re-run",""]]', "after sorting the bank list, only the row that moved is flagged", rows());
  globalThis.Excel = Excel;
}

// Keys a formula can't hold exactly get a plain link; quotes are doubled; a key cell holding an error isn't flagged
{
  const long = "L".repeat(300);
  const { Excel: E5, api: a5 } = createWorkbook({
    sheets: {
      Books: [["Ref", "Amount"], [long, 1], [12.5, 2], ['Say "hi"', 3], ["=NA()", 4]],
      Bank: [["Ref", "Amount"], [long, 9], [12.5, 8], ['Say "hi"', 7], ["=NA()", 6]],
    },
  });
  globalThis.Excel = E5;
  const r7 = await runTool("compare_lists", { left: "Books!A:B", right: "Bank!A:B" }, { undo: [] });
  const R = r7.report_sheet, f = (a) => String(a5.raw(`'${R}'!${a}`)?.f || "");
  ok(f("D2") === `=IF('Books'!$B$2="","",'Books'!$B$2)` && a5.value(`'${R}'!D2`) === 1, "a key over 255 characters gets a plain link", f("D2"));
  ok(f("D3") === `=IF('Books'!$B$3="","",'Books'!$B$3)` && a5.value(`'${R}'!D3`) === 2, "a decimal key gets a plain link", f("D3"));
  ok(f("E4").includes(`'Bank'!$A$4<>"Say ""hi"""`), "quotes in a key are doubled in the formula", f("E4"));
  ok(a5.value(`'${R}'!D5`) === 4 && a5.value(`'${R}'!E5`) === 6, "a key cell holding #N/A still shows its amounts", JSON.stringify(a5.values(`'${R}'!A5:F5`)));
  globalThis.Excel = Excel;
}

// Errors
const e1 = await runTool("compare_lists", { left: "Ledger!A:C", right: "Bank!A:C", key: "Invoice" }, { undo: [] });
ok(/Key column "Invoice"/.test(e1.error || ""), "unknown key column → clear error listing the headers", JSON.stringify(e1));
const e2 = await runTool("compare_lists", { left: "Ledger!A:C", right: "Bank!A:C", compare: ["Memo"] }, { undo: [] });
ok(/"Memo" isn't in both/.test(e2.error || ""), "unknown compare column → clear error", JSON.stringify(e2));

// Undo clears the report
await undoSnapshots(undo);
ok(api.value(`'${S}'!A2`) === "" && api.value(`'${S}'!B1`) === "", "undo clears the report", JSON.stringify(api.values(`'${S}'!A1:B3`)));

console.log(bad ? `\n${bad} failed` : "\nall passed");
process.exit(bad ? 1 : 0);
