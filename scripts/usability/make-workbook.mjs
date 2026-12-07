// Builds the practice workbook and its answer key for the usability sessions.
//   node scripts/usability/make-workbook.mjs
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import XLSX from "xlsx";
import { SALES, LEDGER, BANK, CUSTOMERS, PLANTED, MESSY, CUSTOMERS_CLEAN, CUSTOMER_TOTAL } from "./data.mjs";

const out = path.join(path.dirname(fileURLToPath(import.meta.url)), "../../docs/usability");
const isDate = (v) => typeof v === "string" && /^\d{4}-\d{2}-\d{2}$/.test(v);
const sheet = (rows, widths, moneyCol) => {
  const ws = XLSX.utils.aoa_to_sheet(rows.map((r) => r.map((v) => (isDate(v) ? new Date(v + "T00:00:00Z") : typeof v === "string" && v[0] === "'" ? v.slice(1) : v))), { cellDates: true, UTC: true });
  for (const [addr, cell] of Object.entries(ws)) {
    if (addr[0] === "!") continue;
    if (cell.t === "d") cell.z = "yyyy-mm-dd";
    if (cell.t === "n" && moneyCol && addr.startsWith(moneyCol)) cell.z = "#,##0.00";
  }
  ws["!cols"] = widths.map((wch) => ({ wch }));
  return ws;
};
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, sheet(SALES, [12, 12, 12, 12, 12]), "Sales");
XLSX.utils.book_append_sheet(wb, sheet(LEDGER, [12, 12, 24, 12], "D"), "Ledger");
XLSX.utils.book_append_sheet(wb, sheet(BANK, [12, 12, 32, 12], "D"), "Bank");
XLSX.utils.book_append_sheet(wb, sheet(CUSTOMERS, [13, 22, 12, 12], "D"), "Customers");
fs.writeFileSync(path.join(out, "practice-workbook.xlsx"), XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));

const fmt = (n) => n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const regionTotals = SALES.slice(1).map((r) => [r[0], r.slice(1).reduce((a, b) => a + b, 0)]);
const quarterTotals = [1, 2, 3, 4].map((q) => SALES.slice(1).reduce((s, r) => s + r[q], 0));
const growth = SALES.slice(1).map((r) => [r[0], r[4] / r[1] - 1]).sort((a, b) => b[1] - a[1]);
const key = `# Answer key for the practice workbook

Built by \`node scripts/usability/make-workbook.mjs\`. Keep this away from participants.

## Task 1: Sales totals

| Region | Total |
|---|---|
${regionTotals.map(([r, t]) => `| ${r} | ${t.toLocaleString("en-US")} |`).join("\n")}

Quarter totals: ${quarterTotals.map((t, i) => `Q${i + 1} ${t.toLocaleString("en-US")}`).join(", ")}. Grand total: ${quarterTotals.reduce((a, b) => a + b, 0).toLocaleString("en-US")}.

Fastest growth from Q1 to Q4: **${growth[0][0]}** (${(growth[0][1] * 100).toFixed(0)}%), then ${growth[1][0]} (${(growth[1][1] * 100).toFixed(0)}%).

## Task 2: Ledger vs Bank (6 discrepancies)

| Ref | What's wrong |
|---|---|
${PLANTED.missingFromBank.map((r) => `| ${r} | In Ledger, missing from Bank |`).join("\n")}
${PLANTED.missingFromLedger.map((x) => `| ${x.ref} | In Bank (${fmt(x.amount)}), missing from Ledger |`).join("\n")}
${PLANTED.amountDiffers.map((x) => `| ${x.ref} | Ledger ${fmt(x.ledger)}, Bank ${fmt(x.bank)} (digits swapped) |`).join("\n")}
${PLANTED.duplicateInBank.map((r) => `| ${r} | Appears twice in Bank |`).join("\n")}

## Task 3: Customers

- ${CUSTOMERS.length - 1} rows in the export; **${CUSTOMERS_CLEAN.length} unique customers** after removing 3 duplicate rows (${MESSY.duplicatedRows.join(", ")}).
- Untidy names (extra spaces or wrong capitals): ${MESSY.untidyNames.join(", ")}.
- Balances stored as text, which a SUM skips: ${MESSY.textBalances.join(", ")}.
- **Correct total balance: ${fmt(CUSTOMER_TOTAL)}.** A SUM over the raw export gives a different, wrong number.
`;
fs.writeFileSync(path.join(out, "answer-key.md"), key);
console.log("wrote practice-workbook.xlsx and answer-key.md");
