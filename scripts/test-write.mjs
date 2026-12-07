// Tests for write_range's warning when it replaces existing cells.
//   node scripts/test-write.mjs
import { createWorkbook } from "./lib/mock-excel.mjs";

let bad = 0;
const ok = (cond, name, detail = "") => { console.log(`${cond ? "✓" : "✗"} ${name}${cond ? "" : "  " + detail}`); if (!cond) bad++; };

const { Excel, api } = createWorkbook({
  sheets: { Sales: [["Region", "Q1"], ["North", 120], ["South", 98], ["Andes", 60]] },
});
globalThis.Excel = Excel;
const { runTool, replacedCells } = await import("../public/js/tools.js");

// The slip from the benchmark: a Total row written over the last data row.
const over = await runTool("write_range", { sheet: "Sales", address: "A4", values: [["Total", "=SUM(B2:B3)"]] }, { undo: [] });
ok(over.replaced_cells?.count === 2 && /already had content/.test(over.warning || ""), "writing a total over a data row warns", JSON.stringify(over));
ok(JSON.stringify(over.replaced_cells?.cells) === '[{"cell":"A4","was":"Andes"},{"cell":"B4","was":60}]', "lists each replaced cell with what was there", JSON.stringify(over.replaced_cells));

// Writing into empty space doesn't warn.
const fresh = await runTool("write_range", { sheet: "Sales", address: "A6", values: [["Total", "=SUM(B2:B4)"]] }, { undo: [] });
ok(!fresh.warning && !fresh.replaced_cells, "writing into empty cells doesn't warn", JSON.stringify(fresh));

// Rewriting the same content doesn't warn (number 120 vs "120", same formula).
const same = await runTool("write_range", { sheet: "Sales", address: "A2", values: [["North", "120"]] }, { undo: [] });
ok(!same.warning, "rewriting identical content doesn't warn", JSON.stringify(same));
const sameF = await runTool("write_range", { sheet: "Sales", address: "B6", values: [["=SUM(B2:B4)"]] }, { undo: [] });
ok(!sameF.warning, "rewriting the same formula doesn't warn", JSON.stringify(sameF));

// Same formula in another case or spacing, and a boolean rewritten as text, aren't "replaced".
const caseRes = await runTool("write_range", { sheet: "Sales", address: "B6", values: [["=sum( b2:b4 )"]] }, { undo: [] });
ok(!caseRes.warning, "the same formula in lower case or with spaces doesn't warn", JSON.stringify(caseRes.replaced_cells));
ok(replacedCells([[true]], [["TRUE"]], 0, 0).count === 0, "TRUE written over the boolean true doesn't count");

// Deliberate edits still go through; the warning is information, not a block.
const edit = await runTool("write_range", { sheet: "Sales", address: "B3", values: [[99]] }, { undo: [] });
ok(api.value("Sales!B3") === 99 && edit.replaced_cells?.count === 1, "a deliberate change is written and reported");

// The label-in-the-value-column slip from the benchmark: "Total" and its SUM stacked in one column.
{
  const { Excel: E2 } = createWorkbook({ sheets: { Payments: [["Payee", "Amount"], ["A", "10"], ["B", "20"]] } });
  globalThis.Excel = E2;
  const stackedRes = await runTool("write_range", { sheet: "Payments", address: "B2", values: [["10"], ["20"], ["Total"], ["=SUM(B2:B3)"]] }, { undo: [] });
  ok(/B4 has the label "Total".*B5.*put "Total" in A4 and the formula in B4, then clear B5/.test(stackedRes.layout_warning || ""), "a Total label stacked above its formula is flagged with the fix", stackedRes.layout_warning);
  const rowRes = await runTool("write_range", { sheet: "Payments", address: "A4", values: [["Total", "=SUM(B2:B3)"]] }, { undo: [] });
  ok(!rowRes.layout_warning, "a normal total row (label left of the formula) isn't flagged");
  const headerRes = await runTool("write_range", { sheet: "Payments", address: "D1", values: [["Total"], ["=B2*2"], ["=B3*2"]] }, { undo: [] });
  ok(!headerRes.layout_warning, "a 'Total' column header above per-row formulas isn't flagged", headerRes.layout_warning);
  const oneRow = await runTool("write_range", { sheet: "Payments", address: "E1", values: [["Total"], ["=SUM(B2:C2)"]] }, { undo: [] });
  ok(!oneRow.layout_warning, "…even when there's only one row under the header", oneRow.layout_warning);
  globalThis.Excel = Excel;
}

// The uneven-rows slip from the benchmark: a Total column and the Total row sent in one block anchored at F1,
// so the total row landed in F8:K8 instead of A8:F8.
{
  const { Excel: E2 } = createWorkbook({ sheets: { S: [["Region", "Q1", "Q2", "Q3", "Q4"], ["North", 1, 2, 3, 4], ["South", 1, 2, 3, 4]] } });
  globalThis.Excel = E2;
  const slip = await runTool("write_range", { sheet: "S", address: "F1", values: [["Total"], ["=SUM(B2:E2)"], ["=SUM(B3:E3)"], ["Total", "=SUM(B2:B3)", "=SUM(C2:C3)"]] }, { undo: [] });
  ok(/F4:H4/.test(slip.shape_warning || "") && /column A/.test(slip.shape_warning), "a longer last row under a block is flagged, with where it went", JSON.stringify(slip));
  const asText = await runTool("write_range", { sheet: "S", address: "J1", values: '[["a"],["b"],["c","d"]]' }, { undo: [] });
  ok(/J3:K3/.test(asText.shape_warning || ""), "…also when values arrive as a JSON string", JSON.stringify(asText));
  const title = await runTool("write_range", { sheet: "S", address: "A10", values: [["Loan schedule"], [], ["Amount", 1000], ["Rate", 0.05]] }, { undo: [] });
  const even = await runTool("write_range", { sheet: "S", address: "A20", values: [["a", "b"], ["c", "d"], ["e", "f"]] }, { undo: [] });
  ok(!title.shape_warning && !even.shape_warning, "a title above a wider table, and even rows, aren't flagged", JSON.stringify([title.shape_warning, even.shape_warning]));
  globalThis.Excel = Excel;
}

// The skipped-last-row slip from the usability pilot: a Total column whose formulas stop one data row early.
{
  const rows = [["Region", "Q1", "Q2"], ["North", 1, 2], ["South", 3, 4], ["East", 5, 6], ["West", 7, 8]];
  const { Excel: E3 } = createWorkbook({ sheets: { S: rows, T: [...rows, ["Total", "=SUM(B2:B5)", "=SUM(C2:C5)"]] } });
  globalThis.Excel = E3;
  const short = await runTool("write_range", { sheet: "S", address: "D1", values: [["Total"], ["=SUM(B2:C2)"], ["=SUM(B3:C3)"]] }, { undo: [] });
  ok(/D2:D3 has one formula per row/.test(short.coverage_warning || "") && /C4:C5 have values/.test(short.coverage_warning) && /fill_down_to_row 5/.test(short.coverage_warning), "per-row formulas that stop above the last data row are flagged, with the rows missed", JSON.stringify(short));
  const full = await runTool("write_range", { sheet: "S", address: "D2", values: [["=SUM(B2:C2)"]], fill_down_to_row: 5 }, { undo: [] });
  ok(!full.coverage_warning, "formulas that reach the last data row aren't flagged", String(full.coverage_warning));
  const aboveTotals = await runTool("write_range", { sheet: "T", address: "D2", values: [["=SUM(B2:C2)"]], fill_down_to_row: 5 }, { undo: [] });
  ok(!aboveTotals.coverage_warning, "a total row of formulas below the data doesn't count as data", String(aboveTotals.coverage_warning));
  globalThis.Excel = Excel;
}

// Pure helper: column letters and the list limit.
const many = replacedCells([Array(30).fill("x")], [Array(30).fill("y")], 0, 25);
ok(many.count === 30 && many.cells.length === 12 && many.cells[0].cell === "Z1" && many.cells[1].cell === "AA1", "counts all, lists the first 12, letters past Z", JSON.stringify(many.cells.slice(0, 2)));

console.log(bad ? `\n${bad} failed` : "\nall passed");
process.exit(bad ? 1 : 0);
