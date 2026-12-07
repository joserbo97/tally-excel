// Tests for the clean_data tool against the stand-in workbook.
//   node scripts/test-clean.mjs
import { createWorkbook } from "./lib/mock-excel.mjs";
import { parseTextNumber, cleanRows } from "../public/js/clean.js";
import { CUSTOMERS, CUSTOMER_TOTAL } from "./usability/data.mjs";

let bad = 0;
const ok = (cond, name, detail = "") => { console.log(`${cond ? "✓" : "✗"} ${name}${cond ? "" : "  " + detail}`); if (!cond) bad++; };

// Text numbers: what converts and what stays text
const conv = { "1,234.50": 1234.5, "$1,200": 1200, "(500)": -500, " 99 ": 99, "-12.5": -12.5, "€3": 3 };
ok(Object.entries(conv).every(([s, n]) => parseTextNumber(s) === n), "amounts written as text convert", JSON.stringify(Object.keys(conv).map(parseTextNumber)));
const stay = ["007", "02134", "1234567890123456", "45%", "2026-03-01", "3/4", "12 apples", "1.234,50", "N/A", ""];
ok(stay.every((s) => parseTextNumber(s) === null), "leading zeros, long IDs, percentages, dates and mixed text stay text", JSON.stringify(stay.map(parseTextNumber)));

// Pure cleaning: names, formulas kept, duplicates ignore case and spaces
const vals = [["ID", "Name", "Amt"], ["A1", "  JOHN  SMITH ", 5], ["A2", "McDonald", "7"], ["a1", "john smith", 5], ["A3", "x", 12]];
const forms = vals.map((r) => [...r]); forms[4][2] = "=C2+C3";
const pure = cleanRows(vals, forms, { hasHeaders: true, caseCols: new Set([1]), removeDuplicates: true });
ok(JSON.stringify(pure.out) === '[["ID","Name","Amt"],["\'A1","John Smith",5],["\'A2","McDonald",7],["\'A3","X","=C2+C3"]]', "trims, re-cases only all-caps/all-lower names, converts, keeps formulas, drops the repeat", JSON.stringify(pure.out));
ok(pure.removed.join() === "3", "the duplicate is matched ignoring case and stray spaces", pure.removed.join());

// The usability workbook's messy customer list, in one call
const { Excel, api } = createWorkbook({ active: "Customers", sheets: { Customers: CUSTOMERS, Other: [["keep"]] } });
globalThis.Excel = Excel;
const { runTool, undoSnapshots, toolRisk } = await import("../public/js/tools.js");
const undo = [];
const r = await runTool("clean_data", { address: "Customers!A:D", remove_duplicates: true, fix_case: ["Name"] }, { undo });
ok(!r.error && r.duplicate_rows_removed === 3 && r.text_to_numbers === 5 && r.spaces_trimmed + r.names_recased === 4, "3 duplicates, 5 text balances and 4 untidy names fixed", JSON.stringify(r).slice(0, 400));
ok(/A1:D31$/.test(r.data_now || ""), "the list now ends at row 31", r.data_now);
const balances = api.values("Customers!D2:D31").flat();
ok(balances.every((v) => typeof v === "number") && Math.abs(balances.reduce((a, b) => a + b, 0) - CUSTOMER_TOTAL) < 0.005, "every balance is a number and they add up to the right total", String(balances.reduce((a, b) => a + b, 0)));
const names = api.values("Customers!B2:B31").flat();
ok(names.includes("Wei Novak") && names.every((n) => n === n.trim() && !/\s\s/.test(n) && n !== n.toUpperCase()), "names are trimmed and properly cased", JSON.stringify(names.filter((n) => n !== n.trim() || /\s\s/.test(n))));
ok(new Set(api.values("Customers!A2:A31").flat()).size === 30 && api.value("Customers!A32") === "" && api.value("Customers!A34") === "", "30 unique customers; the freed rows are empty");
ok(api.value("Other!A1") === "keep", "other sheets untouched");
const again = await runTool("clean_data", { address: "Customers!A:D", remove_duplicates: true, fix_case: ["Name"] }, { undo: [] });
ok(/Nothing needed cleaning/.test(again.note || ""), "running it again changes nothing", JSON.stringify(again));
await undoSnapshots(undo);
ok(api.value("Customers!A34") === "C130" && api.value("Customers!D4") === "3,049.79" && api.value("Customers!B5") === "  wei novak", "undo restores the original list, text balances included", JSON.stringify([api.value("Customers!A34"), api.value("Customers!D4"), api.value("Customers!B5")]));

// Text that must stay text survives the rewrite; a total row with a formula below the list keeps working
{
  const { Excel: E2, api: a2 } = createWorkbook({ sheets: { S: [["Zip", "Qty"], ["'02134", 1], ["'02134", 1], ["'00501", "'2"], ["Total", "=SUM(B2:B4)"]] } });
  globalThis.Excel = E2;
  const z = await runTool("clean_data", { address: "S!A1:B5", remove_duplicates: true }, { undo: [] });
  ok(a2.value("S!A2") === "02134" && a2.value("S!A3") === "00501" && a2.value("S!B3") === 2, "zip codes keep their leading zeros; the text quantity becomes a number", JSON.stringify(a2.values("S!A1:B5")));
  ok(a2.value("S!A4") === "Total" && a2.value("S!B4") === 3 && a2.raw("S!B4")?.f === "=SUM(B2:B3)", "the total row moves up and still sums the list", JSON.stringify([a2.raw("S!B4"), a2.value("S!B4")]));
  globalThis.Excel = Excel;
}

// Cells formatted as Text: after cleaning, no number in the column is left with the Text format
{
  const { Excel: E3, api: a3 } = createWorkbook({ sheets: { S: [["ID", "Amt"], ["a", 1], ["a", 1], ["b", "'2"], ["c", 3], ["d", "'4"]] } });
  globalThis.Excel = E3;
  await E3.run(async (context) => { const ws = context.workbook.worksheets.getItem("S"); ws.getRange("B4").numberFormat = [["@"]]; ws.getRange("B6").numberFormat = [["@"]]; ws.getRange("B2:B3").numberFormat = [["0.00"], ["0.00"]]; await context.sync(); });
  await runTool("clean_data", { address: "S!A:B", remove_duplicates: true }, { undo: [] });
  const fmts = await E3.run(async (context) => { const r = context.workbook.worksheets.getItem("S").getRange("B2:B5"); r.load("numberFormat,values"); await context.sync(); return [r.numberFormat.flat(), r.values.flat()]; });
  ok(!fmts[0].includes("@") && fmts[0][1] === "0.00" && JSON.stringify(fmts[1]) === "[1,2,3,4]", "converted and moved-up numbers take the column's number format, not Text", JSON.stringify(fmts));
  globalThis.Excel = Excel;
}

// Approval and errors
ok(toolRisk("clean_data", { remove_duplicates: true }) === "destructive" && toolRisk("clean_data", {}) === "write", "removing rows asks first; tidying cells doesn't");
const e = await runTool("clean_data", { address: "Customers!A:D", fix_case: ["Nickname"] }, { undo: [] });
ok(/"Nickname" isn't in/.test(e.error || ""), "an unknown column gives a clear error", JSON.stringify(e));

console.log(bad ? `\n${bad} failed` : "\nall passed");
process.exit(bad ? 1 : 0);
