// Formula text helpers shared by the Excel tools and the benchmark's stand-in workbook.

// Shift the relative row numbers in an A1-style formula by dRow, as Excel does when a formula
// is filled down or a row moves. $-anchored rows, whole-column refs and "string literals" are left alone.
// Cell references whose row is relative (B8, $B8; not B$8), outside string literals: [{ ref, row }].
export function relativeRowRefs(f) {
  if (typeof f !== "string") return [];
  const out = [];
  f.split(/("(?:[^"]|"")*")/).forEach((part, i) => {
    if (i % 2) return;
    for (const m of part.matchAll(/(^|[^A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g)) {
      if (!m[4]) out.push({ ref: `${m[2]}${m[3]}${m[5]}`.toUpperCase(), row: Number(m[5]) });
    }
  });
  return out;
}

export function shiftFormulaRows(f, dRow) {
  if (!dRow || typeof f !== "string") return f;
  return f
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(/(^|[^A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, pre, cAbs, col, rAbs, row) =>
            rAbs ? m : `${pre}${cAbs}${col}${rAbs}${Number(row) + dRow}`
          )
    )
    .join("");
}

// Renumber the rows of this sheet's cell references (relative or $-anchored) with `map(row) → row`, for when
// rows of a list are removed and the rows below move up. References to other sheets are left alone.
export function mapFormulaRows(f, map) {
  if (typeof f !== "string") return f;
  return f
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(/(^|[^A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, pre, cAbs, col, rAbs, row) =>
            pre === "!" ? m : `${pre}${cAbs}${col}${rAbs}${map(Number(row))}`
          )
    )
    .join("");
}
