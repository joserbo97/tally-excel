// Pure helpers for the clean_data tool: tidy a list's cells and drop duplicate rows, without retyping it.
import { mapFormulaRows } from "./formulas.js";

// "1,234.50", "$1,200", "(500)", " 99 " → number. Leaves alone anything Excel users keep as text on purpose:
// leading zeros (007, 02134), over 15 digits, percentages, dates, mixed text.
export function parseTextNumber(s) {
  let t = String(s).replace(/[\s ]/g, "");
  let neg = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
  if (t.startsWith("-")) { neg = !neg; t = t.slice(1); }
  t = t.replace(/^[$€£¥]/, "");
  if (!/^(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(t)) return null;
  const digits = t.replace(/[,.]/g, "");
  if (digits.length > 15 || /^0\d/.test(t)) return null;
  const n = Number(t.replace(/,/g, ""));
  return neg ? -n : n;
}

const tidySpaces = (s) => s.replace(/[\s ]+/g, " ").trim();
// Only text that is all capitals or all lower case is re-cased, so "McDonald" and "iPhone" are left alone.
const fixCase = (s) => (/\p{L}/u.test(s) && (s === s.toUpperCase() || s === s.toLowerCase()) ? s.toLowerCase().replace(/(^|[^\p{L}'’])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()) : s);
const isFormula = (f) => typeof f === "string" && f.startsWith("=");
// Text that Excel would turn into a number, date, boolean or formula when written back keeps its text type.
export const keepText = (s) => (/^[=+\-@]|\d|^(true|false)$/i.test(s) ? "'" + s : s);

/**
 * @param values   2D values of the list (header row first when hasHeaders)
 * @param formulas 2D formulas of the same range
 * @param o        { hasHeaders, caseCols:Set<number>, numberCols:Set<number>|null (null = columns that already hold numbers),
 *                   removeDuplicates:boolean, keyCols:number[]|null }
 *                   firstRow: sheet row number (1-based) of the range's first row, to renumber formulas when rows are removed }
 * @returns { out, rows, changes:[{row,col,from,to,kind}], removed:[row offsets], converted:[{row,col}] } - rows/cols are
 *          0-based offsets in the range; `out` is what to write back (kept rows only), `converted` uses kept-row offsets.
 */
export function cleanRows(values, formulas, o = {}) {
  const first = o.hasHeaders === false ? 0 : 1;
  const width = values[0]?.length || 0;
  const numberCols = o.numberCols || new Set(Array.from({ length: width }, (_, c) => c).filter((c) => values.slice(first).some((r, i) => typeof r[c] === "number" && !isFormula(formulas[first + i][c]))));
  const changes = [];
  const cleaned = values.map((row, r) =>
    row.map((v, c) => {
      if (isFormula(formulas[r][c]) || typeof v !== "string" || v === "") return v;
      let t = tidySpaces(v), kind = t !== v ? "spaces" : null;
      if (r >= first) {
        if (o.caseCols?.has(c)) { const cased = fixCase(t); if (cased !== t) { t = cased; kind = "case"; } }
        if (numberCols.has(c)) { const n = parseTextNumber(t); if (n != null) { t = n; kind = "number"; } }
      }
      if (kind) changes.push({ row: r, col: c, from: v, to: t, kind });
      return t;
    })
  );
  const removed = [];
  if (o.removeDuplicates) {
    const cols = o.keyCols?.length ? o.keyCols : Array.from({ length: width }, (_, c) => c);
    const seen = new Set();
    for (let r = first; r < cleaned.length; r++) {
      if (cleaned[r].every((v) => v === "" || v == null)) continue;
      const key = cols.map((c) => String(cleaned[r][c] ?? "").toLowerCase()).join("\u0001");
      if (seen.has(key)) removed.push(r);
      else seen.add(key);
    }
  }
  const gone = new Set(removed);
  // Where each sheet row of the list ends up once the removed rows are gone (rows outside the list don't move).
  const firstRow = o.firstRow || 1, lastRow = firstRow + cleaned.length - 1;
  const moved = (row) => (row < firstRow || row > lastRow ? row : row - removed.filter((r) => firstRow + r < row).length);
  const out = [], converted = [];
  for (let r = 0; r < cleaned.length; r++) {
    if (gone.has(r)) continue;
    for (const ch of changes) if (ch.row === r && ch.kind === "number") converted.push({ row: out.length, col: ch.col });
    out.push(cleaned[r].map((v, c) => (isFormula(formulas[r][c]) ? (removed.length ? mapFormulaRows(formulas[r][c], moved) : formulas[r][c]) : typeof v === "string" ? keepText(v) : v)));
  }
  return { out, changes, removed, converted, numberCols };
}
