/* global Excel */
// Excel tools the agent can call. Each tool has:
//   schema  - the JSON-schema function definition sent to Ollama
//   risk    - "read" | "write" | "destructive" (drives the approval prompt)
//   run     - async (args, ctx) => result object (serialized back to the model)

import { shiftFormulaRows, relativeRowRefs } from "./formulas.js";
import { findColumn, compareRows, issueText, asText } from "./compare.js";
import { cleanRows, keepText } from "./clean.js";

const MAX_READ_CELLS = 3000;
const MAX_FILL_ROWS = 100000;
const MAX_RESULT_CHARS = 14000;

// ---------- helpers ----------
export function colLetter(n) {
  // 0-based column index -> letters
  let s = "";
  n += 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function splitAddress(sheet, address) {
  // Accepts "Sheet1!A1:B2", "'My Sheet'!A1", or plain "A1:B2" + sheet arg.
  let a = String(address || "").trim();
  let s = sheet ? String(sheet).trim() : "";
  const bang = a.lastIndexOf("!");
  if (bang > -1) {
    s = a.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
    a = a.slice(bang + 1);
  }
  a = a.replace(/\$/g, "");
  return { sheet: s, address: a };
}

function getSheet(context, sheetName) {
  return sheetName
    ? context.workbook.worksheets.getItem(sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
}

function getRange(context, sheet, address) {
  const p = splitAddress(sheet, address);
  if (!p.address) throw new Error("An address like 'A1' or 'B2:D10' is required.");
  const ws = getSheet(context, p.sheet);
  return { ws, range: ws.getRange(p.address) };
}

function to2D(values) {
  if (typeof values === "string") {
    try {
      values = JSON.parse(values);
    } catch {
      values = [[values]];
    }
  }
  if (!Array.isArray(values)) values = [[values]];
  if (!values.every(Array.isArray)) values = [values]; // single row given as flat list
  const width = Math.max(1, ...values.map((r) => r.length));
  return values.map((r) =>
    Array.from({ length: width }, (_, i) => {
      const v = r[i];
      if (v === null || v === undefined) return "";
      if (typeof v === "object") return JSON.stringify(v);
      return v;
    })
  );
}

const cellAddr = (row0, col0) => `${colLetter(col0)}${row0 + 1}`;

const ERROR_RX = /^#(REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NUM!|NULL!|SPILL!|CALC!)/;

/** Today as YYYY-MM-DD in local time (toISOString() is UTC and can be a day ahead in the evening). */
export function localDate(d = new Date()) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// Cells whose earlier content (value or formula) was replaced by something different. `after` should be
// what Excel stored (it normalizes formulas, e.g. =sum(b2) → =SUM(B2)); formulas are also compared
// ignoring case and spaces, and values as text (120 = "120", true = "TRUE").
const sameContent = (a, b) => {
  const k = (v) => { const s = String(v ?? ""); return s.startsWith("=") ? s.replace(/\s+/g, "").toUpperCase() : typeof v === "boolean" ? s.toUpperCase() : s; };
  return k(a) === k(b);
};
export function replacedCells(before, after, rowIndex, columnIndex, limit = 12) {
  const cells = [];
  let count = 0;
  for (let r = 0; r < after.length; r++) {
    for (let c = 0; c < after[r].length; c++) {
      const was = before?.[r]?.[c];
      if (was === "" || was == null) continue;
      if (sameContent(was, after[r][c])) continue;
      count++;
      if (cells.length < limit) cells.push({ cell: `${colLetter(columnIndex + c)}${rowIndex + r + 1}`, was });
    }
  }
  return { count, cells };
}

// A "Total" label written directly above its formula in the same column — the value then sits a
// row lower than intended, usually instead of label in column A and formula beside it.
export // A block of equal-length rows followed by one longer last row is usually a total row meant for another
// column: every row starts in the block's first column, so that row lands to the right of where it belongs.
function unevenLastRow(values, firstRow, firstCol) {
  if (!Array.isArray(values) || values.length < 3 || !values.every(Array.isArray)) return null;
  const last = values[values.length - 1], body = values.slice(0, -1).filter((r) => r.length);
  const width = body[0]?.length;
  if (body.length < 2 || !body.every((r) => r.length === width) || last.length <= width) return null;
  const row = firstRow + values.length - 1, from = colLetter(firstCol), to = colLetter(firstCol + last.length - 1);
  return `The last row has ${last.length} cells but the rows above have ${width}. Every row starts in column ${from}, so the last row went into ${from}${row}:${to}${row}. If it was meant to start in another column (a total row usually starts in column A), clear ${from}${row}:${to}${row} and write that row on its own at the right address.`;
}

// Columns of the written block whose last two cells are the same formula one row apart (a per-row formula).
function perRowFormulaColumns(data) {
  if (data.length < 2) return [];
  const norm = (f) => String(f).replace(/\s+/g, "").toUpperCase();
  const prev = data[data.length - 2], last = data[data.length - 1];
  return last.map((v, c) => c).filter((c) => typeof last[c] === "string" && last[c].startsWith("=") && typeof prev[c] === "string" && norm(shiftFormulaRows(prev[c], 1)) === norm(last[c]));
}

// Per-row formulas that stop while the data beside them carries on (a total column that misses the last rows).
// `probe` is [left neighbour, own column] formulas from the last written row downwards.
function stopsShortWarning(probe, lastRow, col, firstFormulaRow) {
  const isData = (v) => v !== "" && v != null && !(typeof v === "string" && v.startsWith("="));
  if (!isData(probe[0][0])) return null;
  let n = 0;
  while (n + 1 < probe.length && isData(probe[n + 1][0]) && (probe[n + 1][1] === "" || probe[n + 1][1] == null)) n++;
  if (!n) return null;
  const L = colLetter(col), left = colLetter(col - 1), rows = n === 1 ? `row ${lastRow + 1}` : `rows ${lastRow + 1}–${lastRow + n}`;
  return `${L}${firstFormulaRow}:${L}${lastRow} has one formula per row, but the data carries on below it: ${left}${lastRow + 1}${n > 1 ? `:${left}${lastRow + n} have values` : " has a value"} and column ${L} is empty there. If ${rows} need${n === 1 ? "s" : ""} the formula too, add it (write the last formula again with fill_down_to_row ${lastRow + n}) and correct anything you computed from this column.`;
}

// Filling down shifts relative rows, like Excel's fill handle. Two slips make every filled row wrong:
// an input cell referenced without $ (=B8 becomes B9, B10…), and a typed number meant as a counter (2, 2, 2…).
function fillDownWarning(given, firstRow, firstCol, extra) {
  if (!extra) return null;
  const template = given[given.length - 1], templateRow = firstRow + given.length - 1;
  const notes = [];
  const moving = [...new Set(template.flatMap((v) => relativeRowRefs(v).filter((r) => r.row < firstRow && templateRow - r.row >= 2).map((r) => r.ref)))];
  if (moving.length) {
    const fixed = moving.map((r) => r.replace(/(\d+)$/, "$$$1"));
    notes.push(`${moving.join(", ")} ${moving.length > 1 ? "are" : "is"} above the filled rows and had no $ on the row, so each filled row points one row further down (${moving[0]} → ${shiftFormulaRows("=" + moving[0], 1).slice(1)} → …). If ${moving.length > 1 ? "they are inputs" : "it is an input"}, write ${fixed.join(", ")} and write the block again.`);
  }
  if (given.length >= 2) {
    const prev = given[given.length - 2];
    template.forEach((v, c) => {
      if (typeof v === "number" && typeof prev[c] === "number" && v !== prev[c]) {
        const col = colLetter(firstCol + c);
        notes.push(`The number ${v} in column ${col} is copied unchanged to every filled row. For a counter, use a formula such as =${col}${templateRow - 1}+1.`);
      }
    });
  }
  return notes.length ? notes.join(" ") : null;
}

function labelAboveTotal(data, rowIndex, columnIndex) {
  for (let r = 0; r + 1 < data.length; r++) {
    for (let c = 0; c < data[r].length; c++) {
      const label = data[r][c];
      const below = data[r + 1][c];
      if (typeof label !== "string" || !/^\s*(grand\s+)?totals?\s*:?\s*$/i.test(label)) continue;
      // Only the last written row, and only an aggregate: a "Total" header above per-row formulas is fine.
      if (r + 1 !== data.length - 1 || rowIndex + r === 0) continue;
      if (typeof below !== "string" || !/^=\s*(SUM|SUBTOTAL|AGGREGATE|SUMIFS?)\s*\(/i.test(below)) continue;
      const at = (dr, dc) => `${colLetter(columnIndex + c + dc)}${rowIndex + r + dr + 1}`;
      const left = c + columnIndex > 0 ? `put "${label.trim()}" in ${at(0, -1)} and the formula in ${at(0, 0)}` : "put the label to the left of the formula";
      return `${at(0, 0)} has the label "${label.trim()}" and its formula is below it in ${at(1, 0)}, in the same column. If you meant a total row, ${left}, then clear ${at(1, 0)}.`;
    }
  }
  return null;
}

function collectErrors(values, rowIndex, columnIndex, limit = 20) {
  const errs = [];
  values.forEach((row, r) =>
    row.forEach((v, c) => {
      if (typeof v === "string" && ERROR_RX.test(v) && errs.length < limit) {
        errs.push(`${cellAddr(rowIndex + r, columnIndex + c)}: ${v}`);
      }
    })
  );
  return errs;
}

// ---------- tool implementations ----------
const tools = {
  get_workbook_info: {
    risk: "read",
    schema: {
      description:
        "Get an overview of the workbook: every sheet with its used range, tables, named ranges, the active sheet and the user's current selection. Call this first when you don't know the workbook layout.",
      parameters: { type: "object", properties: {} },
    },
    async run() {
      return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name,items/visibility,items/position");
        const active = sheets.getActiveWorksheet();
        active.load("name");
        const sel = context.workbook.getSelectedRange();
        sel.load("address");
        const tables = context.workbook.tables;
        tables.load("items/name");
        const names = context.workbook.names;
        names.load("items/name,items/formula");
        await context.sync();

        const used = sheets.items.map((ws) => {
          const u = ws.getUsedRangeOrNullObject(true);
          u.load("address,rowCount,columnCount");
          return u;
        });
        const tableInfo = tables.items.map((t) => {
          const r = t.getRange();
          r.load("address");
          return { t, r };
        });
        await context.sync();

        return {
          active_sheet: active.name,
          selection: sel.address,
          sheets: sheets.items.map((ws, i) => ({
            name: ws.name,
            visible: ws.visibility === "Visible",
            used_range: used[i].isNullObject ? null : used[i].address.split("!").pop(),
            rows: used[i].isNullObject ? 0 : used[i].rowCount,
            columns: used[i].isNullObject ? 0 : used[i].columnCount,
          })),
          tables: tableInfo.map(({ t, r }) => ({ name: t.name, range: r.address })),
          named_ranges: names.items.map((n) => ({ name: n.name, refers_to: n.formula })),
        };
      });
    },
  },

  read_range: {
    risk: "read",
    schema: {
      description:
        "Read cell values and formulas from a range. Use A1 notation, optionally with a sheet prefix (e.g. 'Sales!A1:F50'). Whole columns/rows like 'A:D' are clipped to the used range. Returns raw values row by row plus a map of cells that contain formulas.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Range in A1 notation, e.g. 'A1:D20' or 'Sheet2!B:B'." },
          sheet: { type: "string", description: "Sheet name. Defaults to the active sheet." },
          as_displayed: {
            type: "boolean",
            description: "Return the text as shown in Excel (formatted dates, %, currency) instead of raw values.",
          },
        },
        required: ["address"],
      },
    },
    async run({ address, sheet, as_displayed }) {
      return Excel.run(async (context) => {
        const { ws, range: requested } = getRange(context, sheet, address);
        const used = ws.getUsedRangeOrNullObject(true);
        used.load("address");
        await context.sync();
        let range = used.isNullObject ? null : requested.getIntersectionOrNullObject(used);
        if (range) {
          range.load("address,rowCount,columnCount");
          await context.sync();
        }
        if (!range || range.isNullObject) return { address: splitAddress(sheet, address).address, empty: true, values: [] };

        let truncated = false;
        const maxRows = Math.max(1, Math.floor(MAX_READ_CELLS / range.columnCount));
        if (range.rowCount * range.columnCount > MAX_READ_CELLS) {
          truncated = true;
          range = range.getCell(0, 0).getResizedRange(Math.min(range.rowCount, maxRows) - 1, Math.min(range.columnCount, 60) - 1);
        }
        range.load("address,rowIndex,columnIndex,values,formulas,text,rowCount,columnCount");
        await context.sync();

        const formulas = {};
        range.formulas.forEach((row, r) =>
          row.forEach((f, c) => {
            if (typeof f === "string" && f.startsWith("=")) formulas[cellAddr(range.rowIndex + r, range.columnIndex + c)] = f;
          })
        );
        const out = {
          address: range.address,
          top_left: cellAddr(range.rowIndex, range.columnIndex),
          rows: range.rowCount,
          columns: range.columnCount,
          values: as_displayed ? range.text : range.values,
        };
        if (Object.keys(formulas).length) out.formulas = formulas;
        const errs = collectErrors(range.values, range.rowIndex, range.columnIndex);
        if (errs.length) out.errors = errs;
        if (truncated) out.note = `Range was larger than ${MAX_READ_CELLS} cells; only ${range.address} returned. Read the rest in chunks.`;
        return out;
      });
    },
  },

  write_range: {
    risk: "write",
    schema: {
      description:
        "Write values and/or formulas into cells. Give the top-left cell (e.g. 'B2') or the full range, plus a 2D array (list of rows). Strings starting with '=' are entered as formulas. The range is automatically sized to the array. Returns the resulting computed values so you can check for errors. To put the same formulas on many rows, don't type every row: write the header and the FIRST formula row only, and set fill_down_to_row — the last row you give is copied down to that row with relative references adjusted, like Excel's fill handle.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Top-left cell or range, e.g. 'A1' or 'Sheet1!A1:C3'." },
          sheet: { type: "string", description: "Sheet name. Defaults to the active sheet." },
          values: {
            type: "array",
            description: "2D array of rows, e.g. [[\"Name\",\"Qty\"],[\"Apples\",3],[\"Total\",\"=SUM(B2:B2)\"]].",
            items: { type: "array", items: {} },
          },
          fill_down_to_row: {
            type: "integer",
            description: "Optional sheet row number (1-based). Copies the last row of `values` down through this row, shifting relative row references (A2 → A3 → …; $A$2 stays). E.g. address 'D1', values [[\"Match\"],[\"=COUNTIF(Bank!A:A,A2)\"]], fill_down_to_row 61 fills D2:D61.",
          },
        },
        required: ["address", "values"],
      },
    },
    async run({ address, sheet, values, fill_down_to_row }, ctx) {
      let data = to2D(values);
      let given = values;
      if (typeof given === "string") try { given = JSON.parse(given); } catch { given = null; }
      return Excel.run(async (context) => {
        const { ws, range: anchor } = getRange(context, sheet, address);
        let fillWarning = null;
        if (fill_down_to_row != null) {
          anchor.load("rowIndex,columnIndex");
          await context.sync();
          const lastRow = anchor.rowIndex + data.length; // 1-based row of the template (last given row)
          const extra = Math.floor(Number(fill_down_to_row)) - lastRow;
          if (!(extra >= 0)) return { error: `fill_down_to_row (${fill_down_to_row}) must be at or below the last written row (${lastRow}).` };
          if (extra > MAX_FILL_ROWS) return { error: `fill_down_to_row would fill ${extra} rows; the limit is ${MAX_FILL_ROWS}.` };
          const template = data[data.length - 1];
          const filled = Array.from({ length: extra }, (_, k) => template.map((v) => (typeof v === "string" && v.startsWith("=") ? shiftFormulaRows(v, k + 1) : v)));
          data = [...data, ...filled];
          fillWarning = fillDownWarning(data.slice(0, lastRow - anchor.rowIndex), anchor.rowIndex + 1, anchor.columnIndex, extra);
        }
        const target = anchor.getCell(0, 0).getResizedRange(data.length - 1, data[0].length - 1);
        target.load("address,formulas,numberFormat");
        ws.load("name");
        await context.sync();
        const previous = target.formulas;
        ctx?.undo?.push({ sheet: ws.name, address: target.address.split("!").pop(), formulas: previous });

        target.formulas = data;
        target.load("address,values,formulas,rowIndex,columnIndex");
        await context.sync();
        const out = { written: target.address, rows: data.length, columns: data[0].length };
        const preview = target.values.slice(0, 40).map((r) => r.slice(0, 20));
        out.result_values = preview;
        const errs = collectErrors(target.values, target.rowIndex, target.columnIndex);
        if (errs.length) out.errors = errs;
        const stacked = labelAboveTotal(data, target.rowIndex, target.columnIndex);
        if (stacked) out.layout_warning = stacked;
        if (fillWarning) out.fill_warning = fillWarning;
        const uneven = fill_down_to_row == null && unevenLastRow(given, target.rowIndex + 1, target.columnIndex);
        if (uneven) out.shape_warning = uneven;
        const perRow = perRowFormulaColumns(data).filter((c) => target.columnIndex + c > 0);
        if (perRow.length) {
          const c = perRow[0], lastIdx = target.rowIndex + data.length - 1;
          const probe = ws.getRangeByIndexes(lastIdx, target.columnIndex + c - 1, Math.min(201, 1048576 - lastIdx), 2);
          probe.load("formulas");
          await context.sync();
          let first = data.length - 1;
          while (first > 0 && typeof data[first - 1][c] === "string" && data[first - 1][c].startsWith("=")) first--;
          const short = stopsShortWarning(probe.formulas, lastIdx + 1, target.columnIndex + c, target.rowIndex + first + 1);
          if (short) out.coverage_warning = short;
        }
        const replaced = replacedCells(previous, target.formulas, target.rowIndex, target.columnIndex);
        if (replaced.count) {
          out.replaced_cells = replaced;
          out.warning = `This replaced ${replaced.count} cell${replaced.count > 1 ? "s" : ""} that already had content (listed in replaced_cells with what was there). If you meant to add something new, you wrote over existing data: write it back, or Undo, and put the new cells in empty space (e.g. the first empty row below the data). If you meant to change them, carry on.`;
        }
        return out;
      });
    },
  },

  clear_range: {
    risk: "destructive",
    schema: {
      description: "Clear a range's contents, formats, or both.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          what: { type: "string", enum: ["all", "contents", "formats"], description: "Default 'contents'." },
        },
        required: ["address"],
      },
    },
    async run({ address, sheet, what = "contents" }, ctx) {
      return Excel.run(async (context) => {
        const { ws, range } = getRange(context, sheet, address);
        range.load("address,formulas");
        ws.load("name");
        await context.sync();
        if (what !== "formats") ctx?.undo?.push({ sheet: ws.name, address: range.address.split("!").pop(), formulas: range.formulas });
        const map = { all: "All", contents: "Contents", formats: "Formats" };
        range.clear(map[what] || "Contents");
        await context.sync();
        return { cleared: range.address, what };
      });
    },
  },

  format_range: {
    risk: "write",
    schema: {
      description:
        "Format a range: font, fill, number format, alignment, borders, column width / row height, wrap, merge. Only the properties you pass are changed.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          bold: { type: "boolean" },
          italic: { type: "boolean" },
          underline: { type: "boolean" },
          font_size: { type: "number" },
          font_color: { type: "string", description: "Hex like '#1F4E79'." },
          fill_color: { type: "string", description: "Hex background color, or 'none' to remove." },
          number_format: {
            type: "string",
            description: "Excel number format, e.g. '#,##0.00', '0.0%', '$#,##0', 'yyyy-mm-dd'.",
          },
          horizontal_alignment: { type: "string", enum: ["Left", "Center", "Right", "General"] },
          vertical_alignment: { type: "string", enum: ["Top", "Center", "Bottom"] },
          wrap_text: { type: "boolean" },
          borders: { type: "string", enum: ["all", "outline", "bottom", "none"] },
          border_color: { type: "string", description: "Hex border color. Default '#BFBFBF'." },
          column_width: { type: "number", description: "Width in points." },
          row_height: { type: "number", description: "Height in points." },
          autofit: { type: "boolean", description: "Autofit column widths to content." },
          merge: { type: "boolean", description: "true to merge the cells, false to unmerge." },
        },
        required: ["address"],
      },
    },
    async run(a) {
      return Excel.run(async (context) => {
        const { range } = getRange(context, a.sheet, a.address);
        const f = range.format;
        if (a.bold !== undefined) f.font.bold = !!a.bold;
        if (a.italic !== undefined) f.font.italic = !!a.italic;
        if (a.underline !== undefined) f.font.underline = a.underline ? "Single" : "None";
        if (a.font_size) f.font.size = a.font_size;
        if (a.font_color) f.font.color = a.font_color;
        if (a.fill_color) a.fill_color === "none" ? f.fill.clear() : (f.fill.color = a.fill_color);
        if (a.horizontal_alignment) f.horizontalAlignment = a.horizontal_alignment;
        if (a.vertical_alignment) f.verticalAlignment = a.vertical_alignment;
        if (a.wrap_text !== undefined) f.wrapText = !!a.wrap_text;
        if (a.column_width) f.columnWidth = a.column_width;
        if (a.row_height) f.rowHeight = a.row_height;
        if (a.merge === true) range.merge(false);
        if (a.merge === false) range.unmerge();
        if (a.number_format) {
          range.load("rowCount,columnCount");
          await context.sync();
          range.numberFormat = Array.from({ length: range.rowCount }, () => Array(range.columnCount).fill(a.number_format));
        }
        if (a.borders) {
          const edges = {
            all: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"],
            outline: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"],
            bottom: ["EdgeBottom"],
            none: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"],
          }[a.borders];
          for (const e of edges || []) {
            const b = f.borders.getItem(e);
            if (a.borders === "none") b.style = "None";
            else {
              b.style = "Continuous";
              b.color = a.border_color || "#BFBFBF";
            }
          }
        }
        if (a.autofit) f.autofitColumns();
        range.load("address");
        await context.sync();
        return { formatted: range.address };
      });
    },
  },

  manage_sheet: {
    risk: "write",
    schema: {
      description: "Add, rename, delete, copy or activate a worksheet.",
      parameters: {
        type: "object",
        properties: {
          action: { type: "string", enum: ["add", "rename", "delete", "copy", "activate"] },
          name: { type: "string", description: "Sheet to act on (or the new sheet's name for 'add')." },
          new_name: { type: "string", description: "New name for 'rename' or 'copy'." },
        },
        required: ["action", "name"],
      },
    },
    async run({ action, name, new_name }) {
      return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        let ws;
        switch (action) {
          case "add":
            ws = sheets.add(name);
            ws.activate();
            break;
          case "rename":
            ws = sheets.getItem(name);
            ws.name = new_name;
            break;
          case "delete":
            sheets.getItem(name).delete();
            await context.sync();
            return { deleted: name };
          case "copy":
            ws = sheets.getItem(name).copy("End");
            if (new_name) ws.name = new_name;
            ws.activate();
            break;
          case "activate":
            ws = sheets.getItem(name);
            ws.activate();
            break;
          default:
            throw new Error(`Unknown action ${action}`);
        }
        ws.load("name");
        await context.sync();
        return { action, sheet: ws.name };
      });
    },
  },

  insert_delete_cells: {
    risk: "write",
    schema: {
      description:
        "Insert or delete whole rows ('5:7'), whole columns ('C:D') or a block of cells ('B2:C4', shifting cells down/right on insert or up/left on delete).",
      parameters: {
        type: "object",
        properties: {
          action: { type: "string", enum: ["insert", "delete"] },
          address: { type: "string", description: "e.g. '5:7' for rows, 'C:D' for columns." },
          sheet: { type: "string" },
          shift: { type: "string", enum: ["down", "right", "up", "left"], description: "Only for cell blocks." },
        },
        required: ["action", "address"],
      },
    },
    async run({ action, address, sheet, shift }) {
      return Excel.run(async (context) => {
        const { range } = getRange(context, sheet, address);
        const addr = splitAddress(sheet, address).address;
        const isRows = /^\d+(:\d+)?$/.test(addr);
        const isCols = /^[A-Za-z]+(:[A-Za-z]+)?$/.test(addr);
        if (action === "insert") {
          range.insert(isRows ? "Down" : isCols ? "Right" : shift === "right" ? "Right" : "Down");
        } else {
          range.delete(isRows ? "Up" : isCols ? "Left" : shift === "left" ? "Left" : "Up");
        }
        await context.sync();
        return { action, address: addr };
      });
    },
  },

  create_table: {
    risk: "write",
    schema: {
      description: "Convert a range into an Excel table (with filter buttons and banded rows).",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string" },
          sheet: { type: "string" },
          has_headers: { type: "boolean", description: "Default true." },
          name: { type: "string", description: "Table name, no spaces." },
          style: { type: "string", description: "e.g. 'TableStyleMedium2' (default), 'TableStyleLight9'." },
        },
        required: ["address"],
      },
    },
    async run({ address, sheet, has_headers = true, name, style }) {
      return Excel.run(async (context) => {
        const { ws } = getRange(context, sheet, address);
        const t = ws.tables.add(splitAddress(sheet, address).address, has_headers);
        if (name) t.name = name.replace(/\s+/g, "_");
        t.style = style || "TableStyleMedium2";
        t.load("name");
        const r = t.getRange();
        r.load("address");
        await context.sync();
        return { table: t.name, range: r.address };
      });
    },
  },

  create_chart: {
    risk: "write",
    schema: {
      description: "Create a chart from a data range (first row/column used as labels).",
      parameters: {
        type: "object",
        properties: {
          source: { type: "string", description: "Data range including headers, e.g. 'A1:C13'." },
          sheet: { type: "string" },
          type: {
            type: "string",
            enum: ["column", "bar", "line", "pie", "doughnut", "area", "scatter", "stacked_column", "combo_line_markers"],
          },
          title: { type: "string" },
          position: { type: "string", description: "Top-left cell to place the chart, e.g. 'H2'." },
          series_by: {
            type: "string",
            enum: ["auto", "columns", "rows"],
            description: "'columns': each column header after the first is a series (in the legend) and the first column's labels go along the axis. 'rows': each row label is a series and the header row goes along the axis.",
          },
        },
        required: ["source", "type"],
      },
    },
    async run({ source, sheet, type, title, position, series_by = "auto" }) {
      const types = {
        column: "ColumnClustered",
        bar: "BarClustered",
        line: "Line",
        pie: "Pie",
        doughnut: "Doughnut",
        area: "Area",
        scatter: "XYScatter",
        stacked_column: "ColumnStacked",
        combo_line_markers: "LineMarkers",
      };
      return Excel.run(async (context) => {
        const { ws, range } = getRange(context, sheet, source);
        range.load("rowCount,columnCount");
        await context.sync();
        const small = range.rowCount * range.columnCount <= 50000; // whole-column sources: skip reading values
        if (small) range.load("values");
        // Excel's "Auto" makes series of whichever side is shorter; resolve it so the result can say what was charted.
        let by = { auto: "Auto", columns: "Columns", rows: "Rows" }[series_by] || "Auto";
        if (by === "Auto") by = range.rowCount >= range.columnCount ? "Columns" : "Rows";
        const chart = ws.charts.add(types[type] || "ColumnClustered", range, by);
        if (title) {
          chart.title.text = title;
          chart.title.visible = true;
        }
        if (position) {
          const start = ws.getRange(splitAddress(null, position).address);
          chart.setPosition(start);
        }
        chart.load("name");
        await context.sync();
        // Say what ended up in the legend and on the axis, so the model can check the orientation without more calls.
        if (!small) return { chart: chart.name, type: types[type], series_by: by.toLowerCase() };
        const v = range.values, label = (x) => String(x ?? "");
        const headers = v[0].slice(1).map(label), rowLabels = v.slice(1).map((r) => label(r[0]));
        const [series, axis] = by === "Columns" ? [headers, rowLabels] : [rowLabels, headers];
        const cap = (a) => (a.length > 12 ? [...a.slice(0, 12), `…${a.length - 12} more`] : a);
        return { chart: chart.name, type: types[type], series_by: by.toLowerCase(), series: cap(series), axis_labels: cap(axis) };
      });
    },
  },

  sort_range: {
    risk: "write",
    schema: {
      description: "Sort a range by one or more columns.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "Whole data block including the header row if any." },
          sheet: { type: "string" },
          keys: {
            type: "array",
            description: "Sort keys in priority order.",
            items: {
              type: "object",
              properties: {
                column: { type: "integer", description: "0-based column offset inside the range." },
                ascending: { type: "boolean" },
              },
              required: ["column"],
            },
          },
          has_headers: { type: "boolean", description: "Default true." },
        },
        required: ["address", "keys"],
      },
    },
    async run({ address, sheet, keys, has_headers = true }) {
      return Excel.run(async (context) => {
        const { range } = getRange(context, sheet, address);
        const fields = (keys || []).map((k) => ({ key: Number(k.column) || 0, ascending: k.ascending !== false }));
        range.sort.apply(fields, false, has_headers, "Rows");
        range.load("address");
        await context.sync();
        return { sorted: range.address, keys: fields };
      });
    },
  },

  compare_lists: {
    risk: "write",
    schema: {
      description:
        "Reconcile or compare two lists by a key column, e.g. ledger vs bank statement, invoices vs payments, this month's list vs last month's. Does all the matching in one step and writes a discrepancy report to a new sheet: keys missing from either side, values that differ (both values plus the difference), and duplicate keys. The report's values are live links to the matched cells in the source sheets; if a source list is sorted later, a value whose row moved shows 'Row moved: re-run'. Use this for any list matching or reconciliation instead of comparing rows by reading them or building COUNTIF/XLOOKUP helper columns yourself. Both ranges need a header row. Afterwards, report the counts it returns.",
      parameters: {
        type: "object",
        properties: {
          left: { type: "string", description: "First list including its header row. Prefer whole columns, e.g. 'Ledger!A:C'; a range that stops early is extended to the end of the list." },
          right: { type: "string", description: "Second list including its header row, e.g. 'Bank!A:C'. Don't assume it has as many rows as the first list." },
          key: { type: "string", description: "Header name (or column letter) of the column to match on, e.g. 'Ref'. Defaults to the first column. Use right_key if the second list names it differently." },
          right_key: { type: "string", description: "Key column header in the second list, if different from `key`." },
          compare: {
            type: "array",
            items: { type: "string" },
            description: "Headers of the columns whose values must agree, e.g. ['Amount']. Defaults to every column with the same header on both sides (except the key).",
          },
          output_sheet: { type: "string", description: "Name for the new report sheet. Default 'Reconciliation'; a number is added if it already exists." },
          left_label: { type: "string", description: "Name for the first list in the report. Defaults to its sheet name." },
          right_label: { type: "string", description: "Name for the second list in the report. Defaults to its sheet name." },
          tolerance: { type: "number", description: "Largest numeric difference treated as equal. Default 0.005." },
        },
        required: ["left", "right"],
      },
    },
    async run(a, ctx) {
      return Excel.run(async (context) => {
        const readList = async (addr) => {
          const { ws, range: requested } = getRange(context, "", addr);
          const used = ws.getUsedRangeOrNullObject(true);
          ws.load("name");
          used.load("address");
          await context.sync();
          let range = used.isNullObject ? null : requested.getIntersectionOrNullObject(used);
          if (range) range.load("values,rowIndex,columnIndex,rowCount,columnCount");
          if (!used.isNullObject) used.load("rowIndex,rowCount");
          await context.sync();
          if (!range || range.isNullObject || range.rowCount < 2) throw new Error(`${addr} has no data rows under a header row.`);
          // A list is the whole block: if rows right below the given range still hold data in its columns
          // (e.g. a guessed 'Bank!A1:C61' when the bank has 62 rows), extend the range through them.
          let extended = null;
          const below = used.rowIndex + used.rowCount - (range.rowIndex + range.rowCount);
          if (below > 0) {
            const tail = range.getCell(range.rowCount - 1, 0).getOffsetRange(1, 0).getResizedRange(below - 1, range.columnCount - 1);
            tail.load("values");
            await context.sync();
            let more = 0;
            while (more < tail.values.length && tail.values[more].some((v) => v !== "" && v != null)) more++;
            if (more) {
              const from = range.address.split("!").pop();
              range = range.getResizedRange(more, 0);
              range.load("address,values,rowIndex,columnIndex,rowCount,columnCount");
              await context.sync();
              extended = `${ws.name}!${from} → ${range.address.split("!").pop()} (the list continues below the given range)`;
            }
          }
          if (range.rowCount * range.columnCount > 200000) throw new Error(`${addr} is too large to compare (over 200,000 cells).`);
          return { sheet: ws.name, values: range.values, rowIndex: range.rowIndex, columnIndex: range.columnIndex, rowCount: range.rowCount, extended };
        };
        const left = await readList(a.left);
        const right = await readList(a.right);
        const lh = left.values[0], rh = right.values[0];
        const lk = a.key ? findColumn(lh, a.key, left.columnIndex) : 0;
        const rk = a.right_key || a.key ? findColumn(rh, a.right_key || a.key, right.columnIndex) : 0;
        if (lk < 0) return { error: `Key column "${a.key}" isn't in the header row of ${a.left}. Headers: ${lh.join(", ")}` };
        if (rk < 0) return { error: `Key column "${a.right_key || a.key}" isn't in the header row of ${a.right}. Headers: ${rh.join(", ")}` };
        let names = Array.isArray(a.compare) && a.compare.length ? a.compare.map(String)
          : lh.filter((h, i) => i !== lk && String(h).trim() && findColumn(rh, h) > -1 && findColumn(rh, h) !== rk).map(String);
        const fields = [];
        for (const name of names) {
          const l = findColumn(lh, name, left.columnIndex), r = findColumn(rh, name, right.columnIndex);
          if (l < 0 || r < 0) return { error: `Column "${name}" isn't in both header rows. ${a.left}: ${lh.join(", ")}. ${a.right}: ${rh.join(", ")}` };
          fields.push({ name: String(lh[l]).trim() || name, l, r });
        }
        const res = compareRows(left.values.slice(1), right.values.slice(1), { lk, rk, fields, tolerance: Number.isFinite(Number(a.tolerance)) ? Number(a.tolerance) : 0.005 });
        let lName = a.left_label || left.sheet, rName = a.right_label || right.sheet;
        if (lName === rName) { lName = a.left_label || "List 1"; rName = a.right_label || "List 2"; }

        // New report sheet with a free name.
        const base = String(a.output_sheet || "Reconciliation").slice(0, 28);
        let outName = base;
        for (let n = 2; ; n++) {
          const probe = context.workbook.worksheets.getItemOrNullObject(outName);
          probe.load("name");
          await context.sync();
          if (probe.isNullObject) break;
          outName = `${base} ${n}`;
        }
        const out = context.workbook.worksheets.add(outName);

        // Live links to the exact cells the matching used (='Bank'!$C$13), so the report can't disagree
        // with it: an Excel lookup would match keys differently (no trimming, 123 ≠ "123").
        // Sorting a list moves its values but not these links, so each link first checks that its row still
        // holds the key it matched (written into the formula as that row's own value), and says so if not.
        const cellRef = (list, i, col) => `'${list.sheet.replace(/'/g, "''")}'!$${colLetter(list.columnIndex + col)}$${list.rowIndex + 2 + i}`;
        const keyLiteral = (v) => {
          // Excel reads 15 digits of a number in a formula and at most 255 characters of text; other keys get no check.
          if (typeof v === "number") return Number.isInteger(v) && Math.abs(v) < 1e15 ? String(v) : null;
          const text = typeof v === "string" && !/[\u0000-\u001f]/.test(v) ? v.replace(/"/g, '""') : null;
          return text != null && text.length <= 255 ? `"${text}"` : null;
        };
        const link = (list, i, col, k) => {
          if (i == null) return "";
          const c = cellRef(list, i, col), key = keyLiteral(list.values[i + 1][k]);
          const value = `IF(${c}="","",${c})`;
          // IFERROR: a key cell that holds an Excel error (#N/A) isn't treated as moved.
          return key == null ? `=${value}` : `=IF(IFERROR(${cellRef(list, i, k)}<>${key},FALSE),"Row moved: re-run",${value})`;
        };
        const fieldOf = (name) => fields.find((f) => f.name === name);
        const MAX_ROWS = 5000;
        const issues = res.issues.slice(0, MAX_ROWS);
        const rows = [[String(lh[lk]).trim() || "Key", "Issue", "Field", `${lName} value`, `${rName} value`, `Difference (${rName} − ${lName})`]];
        issues.forEach((it, i) => {
          const r = i + 2, f = fieldOf(it.field);
          rows.push([
            asText(it.raw),
            issueText(it, lName, rName),
            it.field || "",
            f ? link(left, it.li, f.l, lk) : "",
            f ? link(right, it.ri, f.r, rk) : "",
            f ? `=IF(AND(ISNUMBER(D${r}),ISNUMBER(E${r})),E${r}-D${r},"")` : "",
          ]);
        });
        if (!issues.length) rows.push(["", "No discrepancies", "", "", "", ""]);
        const counts = {
          [`missing from ${rName}`]: res.issues.filter((x) => x.type === "missing_right").length,
          [`missing from ${lName}`]: res.issues.filter((x) => x.type === "missing_left").length,
          value_mismatches: res.issues.filter((x) => x.type === "mismatch").length,
          [`duplicates in ${lName}`]: res.issues.filter((x) => x.type === "duplicate_left").length,
          [`duplicates in ${rName}`]: res.issues.filter((x) => x.type === "duplicate_right").length,
        };
        rows.push(["", "", "", "", "", ""]);
        rows.push(["Discrepancies", res.issues.length, issues.length < res.issues.length ? `Only the first ${MAX_ROWS} are listed above.` : "", "", "", ""]);
        rows.push(["Compared", `${res.left_keys} keys in ${lName}, ${res.right_keys} in ${rName}, ${res.matched_keys} on both`, "", "", "", ""]);
        rows.push(["Checked", localDate(), "", "", "", ""]);

        const target = out.getRange("A1").getResizedRange(rows.length - 1, 5);
        target.load("address,formulas");
        await context.sync();
        ctx?.undo?.push({ sheet: outName, address: target.address.split("!").pop(), formulas: target.formulas });
        target.formulas = rows;
        const header = out.getRange("A1:F1");
        header.format.font.bold = true;
        header.format.fill.color = "#E7F0EC";
        if (issues.length) out.getRange(`D2:F${issues.length + 1}`).numberFormat = Array.from({ length: issues.length }, () => ["#,##0.00", "#,##0.00", "#,##0.00"]);
        out.getRange(`A${rows.length - 2}`).format.font.bold = true;
        target.format.autofitColumns();
        out.activate();
        target.load("address");
        await context.sync();
        return {
          written: target.address,
          report_sheet: outName,
          discrepancies: res.issues.length,
          counts,
          compared: { [lName]: res.left_keys, [rName]: res.right_keys, on_both: res.matched_keys, fields: fields.map((f) => f.name) },
          items: res.issues.slice(0, 40).map((x) => [x.raw, issueText(x, lName, rName), x.left, x.right]),
          ...([left.extended, right.extended].some(Boolean) ? { ranges_extended: [left.extended, right.extended].filter(Boolean) } : {}),
          ...(res.issues.length > 40 ? { note: `Showing the first 40 of ${res.issues.length}; ${issues.length < res.issues.length ? `the first ${MAX_ROWS} are` : "all are"} on ${outName}.` } : {}),
        };
      });
    },
  },

  clean_data: {
    // Removing rows asks first (under the default "Ask before" setting); tidying cells doesn't.
    risk: (a) => (a.remove_duplicates ? "destructive" : "write"),
    schema: {
      description:
        "Clean a list in place, in one step, without retyping it: trims stray spaces, turns numbers stored as text ('1,234.50', '$1,200', '(500)') into real numbers, optionally fixes names typed in ALL CAPS or all lower case, and optionally removes duplicate rows. Returns what it changed. Use this for any 'clean up / tidy / dedupe / fix this export' request instead of rewriting rows with write_range. Dates and the layout are not changed.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: "The list including its header row. Prefer whole columns, e.g. 'Customers!A:D'." },
          sheet: { type: "string" },
          remove_duplicates: { type: "boolean", description: "Remove rows that repeat an earlier row (ignoring case and stray spaces). The first copy is kept and the rows below move up. Default false." },
          duplicate_key: { type: "array", items: { type: "string" }, description: "Headers (or column letters) that identify a row, e.g. ['Customer ID']. Default: the whole row must match." },
          fix_case: { type: "array", items: { type: "string" }, description: "Headers (or column letters) of name-like columns where 'JOHN SMITH' and 'maria lopez' should become 'John Smith' and 'Maria Lopez'. Mixed-case text is left alone. Default: none." },
          number_columns: { type: "array", items: { type: "string" }, description: "Headers (or column letters) whose text should become numbers. Default: every column that already holds some real numbers." },
          has_headers: { type: "boolean", description: "Default true." },
        },
        required: ["address"],
      },
    },
    async run(a, ctx) {
      return Excel.run(async (context) => {
        const { ws, range: requested } = getRange(context, a.sheet, a.address);
        const used = ws.getUsedRangeOrNullObject(true);
        ws.load("name");
        used.load("address");
        await context.sync();
        const range = used.isNullObject ? null : requested.getIntersectionOrNullObject(used);
        if (range) range.load("address,values,formulas,numberFormat,rowIndex,columnIndex,rowCount,columnCount");
        await context.sync();
        if (!range || range.isNullObject) return { error: `${a.address} is empty.` };
        if (range.rowCount * range.columnCount > 200000) return { error: `${a.address} is too large to clean in one step (over 200,000 cells).` };
        const hasHeaders = a.has_headers !== false;
        const headers = range.values[0];
        const cols = (list, what) => {
          const out = [];
          for (const name of Array.isArray(list) ? list : list ? [list] : []) {
            const c = findColumn(hasHeaders ? headers : Array(range.columnCount).fill(""), name, range.columnIndex);
            if (c < 0 || c >= range.columnCount) throw new Error(`${what} column "${name}" isn't in ${range.address}.${hasHeaders ? ` Headers: ${headers.join(", ")}` : ""}`);
            out.push(c);
          }
          return out;
        };
        const numberCols = a.number_columns?.length ? new Set(cols(a.number_columns, "Number")) : null;
        const res = cleanRows(range.values, range.formulas, { hasHeaders, caseCols: new Set(cols(a.fix_case, "Name")), numberCols, removeDuplicates: !!a.remove_duplicates, keyCols: cols(a.duplicate_key, "Key"), firstRow: range.rowIndex + 1 });
        const cell = (r, c) => `${colLetter(range.columnIndex + c)}${range.rowIndex + r + 1}`;
        const count = (kind) => res.changes.filter((ch) => ch.kind === kind).length;
        const summary = { cleaned: range.address, spaces_trimmed: count("spaces"), names_recased: count("case"), text_to_numbers: count("number"), duplicate_rows_removed: res.removed.length };
        if (!res.changes.length && !res.removed.length) return { ...summary, note: "Nothing needed cleaning." };

        // The undo copy keeps text as text ("3,049.79" would come back as a number if written plainly).
        const original = range.formulas.map((row, i) => row.map((f, j) => (typeof range.values[i][j] === "string" && !(typeof f === "string" && f.startsWith("=")) ? keepText(range.values[i][j]) : f)));
        ctx?.undo?.push({ sheet: ws.name, address: range.address.split("!").pop(), formulas: original });
        const kept = res.out.length, width = range.columnCount;
        const target = ws.getRangeByIndexes(range.rowIndex, range.columnIndex, kept, width);
        // A cell formatted as Text shows a number left-aligned as if it were text. Converted cells, and Text-formatted
        // cells that now hold a number because rows moved up, get their column's usual number format.
        const usualFormat = (col) => {
          const formats = range.numberFormat.map((r) => r[col]).filter((f, i) => f !== "@" && typeof range.values[i][col] === "number");
          return formats.sort((x, y) => formats.filter((f) => f === y).length - formats.filter((f) => f === x).length)[0] || "General";
        };
        const wasConverted = new Set(res.converted.map(({ row, col }) => `${row},${col}`));
        for (const col of res.numberCols) {
          const usual = usualFormat(col);
          for (let row = hasHeaders ? 1 : 0; row < kept; row++) {
            if (typeof res.out[row][col] !== "number") continue;
            if (range.numberFormat[row][col] === "@" || (wasConverted.has(`${row},${col}`) && range.numberFormat[row][col] !== usual))
              ws.getRangeByIndexes(range.rowIndex + row, range.columnIndex + col, 1, 1).numberFormat = [[usual]];
          }
        }
        target.formulas = res.out;
        if (kept < range.rowCount) ws.getRangeByIndexes(range.rowIndex + kept, range.columnIndex, range.rowCount - kept, width).clear("Contents");
        target.load("address");
        await context.sync();

        const show = (v) => (typeof v === "string" ? JSON.stringify(v) : String(v));
        summary.examples = res.changes.slice(0, 12).map((ch) => `${cell(ch.row, ch.col)}: ${show(ch.from)} → ${show(ch.to)}`);
        if (res.changes.length > 12) summary.examples.push(`…and ${res.changes.length - 12} more`);
        if (res.removed.length) {
          summary.removed_rows = res.removed.slice(0, 20).map((r) => `row ${range.rowIndex + r + 1}: ${range.values[r].slice(0, 4).map((v) => String(v).trim()).join(", ")}`);
          summary.data_now = target.address;
          summary.note = `The list now ends at row ${range.rowIndex + kept}; the ${res.removed.length} row${res.removed.length > 1 ? "s" : ""} freed below it were cleared. Formulas elsewhere that pointed at specific rows of this list should be checked.`;
        }
        return summary;
      });
    },
  },

  find_cells: {
    risk: "read",
    schema: {
      description: "Search the workbook (or one sheet) for cells containing text or a number. Returns up to 50 matching cell addresses with values.",
      parameters: {
        type: "object",
        properties: {
          query: { type: "string" },
          sheet: { type: "string", description: "Limit to one sheet." },
          match_case: { type: "boolean" },
          whole_cell: { type: "boolean", description: "Match the entire cell content." },
        },
        required: ["query"],
      },
    },
    async run({ query, sheet, match_case = false, whole_cell = false }) {
      return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        const targets = sheet ? sheets.items.filter((s) => s.name === sheet) : sheets.items;
        const found = targets.map((ws) => {
          const r = ws.findAllOrNullObject(String(query), { completeMatch: whole_cell, matchCase: match_case });
          r.load("address");
          r.areas.load("items/address,items/values");
          return { ws, r };
        });
        await context.sync();
        const matches = [];
        for (const { r } of found) {
          if (r.isNullObject) continue;
          for (const area of r.areas.items) {
            if (matches.length >= 50) break;
            matches.push({ address: area.address, value: area.values[0][0] });
          }
        }
        return { query, count: matches.length, matches };
      });
    },
  },

  select_range: {
    risk: "read",
    schema: {
      description: "Select (and scroll to) a range so the user can see it.",
      parameters: {
        type: "object",
        properties: { address: { type: "string" }, sheet: { type: "string" } },
        required: ["address"],
      },
    },
    async run({ address, sheet }) {
      return Excel.run(async (context) => {
        const { ws, range } = getRange(context, sheet, address);
        ws.activate();
        range.select();
        range.load("address");
        await context.sync();
        return { selected: range.address };
      });
    },
  },

  read_document: {
    risk: "read",
    schema: {
      description:
        "Read a file the user attached in the panel — PDF, Word (.docx/.doc/.rtf/.odt) or spreadsheet (.xlsx/.xls/.xlsm/.csv/.ods) — identified by doc_id from the '[Attached …]' note in their message. Tables come back as | rows, headings as # lines. PDFs: text is marked '=== Page N of M ===', use page=N to jump to a page and as_image=true to SEE a page (charts, scans). Word: the first read returns an outline of headings with start offsets; pass start=<offset> to jump. Spreadsheets: shown as '| row | A | B | … |' with formulas in ⟨⟩; use sheet=<name> to jump to a sheet; to copy data into this workbook use import_from_file, not write_range. Presentations (.pptx/.odp): '=== Slide N of M: title ===' with bullets, tables, '[Chart …]' data tables (the chart's underlying numbers) and speaker notes; use page=N to jump to slide N. Use start=next_start to continue reading.",
      parameters: {
        type: "object",
        properties: {
          doc_id: { type: "string", description: "The doc_id from the attachment note." },
          page: { type: "integer", description: "PDFs: 1-based page to jump to. Presentations: slide number." },
          sheet: { type: "string", description: "Spreadsheets: sheet name to jump to." },
          start: { type: "integer", description: "Character offset (next_start) to continue reading." },
          as_image: { type: "boolean", description: "Also attach an image of the page." },
          max_chars: { type: "integer", description: "1000-20000, default 8000." },
        },
        required: ["doc_id"],
      },
    },
    async run({ doc_id, page, sheet, start, as_image, max_chars }) {
      return postJson("/docs/read", { doc_id, page, sheet, start, as_image, max_chars });
    },
  },

  import_from_file: {
    risk: "write",
    schema: {
      description:
        "Bring data from an attached (or web-fetched) spreadsheet file into this workbook exactly, without retyping. mode='copy_sheet' inserts a whole sheet as a new worksheet (for .xlsx/.xlsm keeps formatting, column widths and formulas). mode='values' writes a sheet or range (source_range) into a target location, keeping number formats (%, currency, dates); include_formulas=true copies formulas instead of values. ALWAYS use this instead of write_range when moving more than a handful of cells from a file.",
      parameters: {
        type: "object",
        properties: {
          doc_id: { type: "string", description: "doc_id of the attached/fetched spreadsheet." },
          sheet: { type: "string", description: "Source sheet name (default: first sheet)." },
          mode: { type: "string", enum: ["copy_sheet", "values"], description: "Default 'values'." },
          source_range: { type: "string", description: "values mode: e.g. 'A1:F200' (default: whole used range)." },
          target_address: { type: "string", description: "values mode: top-left destination cell, e.g. 'A1' or 'Data!B3'." },
          target_sheet: { type: "string", description: "values mode: destination sheet (default: active). Created if it doesn't exist." },
          include_formulas: { type: "boolean", description: "values mode: copy formulas instead of their results." },
          new_sheet_name: { type: "string", description: "copy_sheet mode: name for the inserted sheet." },
        },
        required: ["doc_id"],
      },
    },
    async run(a, ctx) {
      return a.mode === "copy_sheet" ? copySheetFromFile(a) : importValues(a, ctx);
    },
  },

  web_search: {
    risk: "read",
    web: true,
    schema: {
      description:
        "Search the web (DuckDuckGo). Returns titles, URLs and snippets. Use for current facts the workbook doesn't contain: exchange rates, prices, company figures, definitions, statistics. Then use web_fetch on the best result to read the actual numbers.",
      parameters: {
        type: "object",
        properties: {
          query: { type: "string", description: "Short search query. Never include data copied from the workbook." },
          max_results: { type: "integer", description: "1-10, default 6." },
        },
        required: ["query"],
      },
    },
    async run({ query, max_results }) {
      return postJson("/web/search", { query, max_results });
    },
  },

  web_fetch: {
    risk: "read",
    web: true,
    schema: {
      description:
        "Read a public web page or PDF as plain text (table columns kept as | separated rows). Long documents are paged: pass the returned next_start as start to continue. For PDFs, text is marked '=== Page N of M ===', use page=N to jump straight to a page (e.g. after reading the table of contents), and as_image=true to SEE a page (charts, complex tables, scanned PDFs; scanned PDFs return an image automatically). Web pages also return up to 25 links.",
      parameters: {
        type: "object",
        properties: {
          url: { type: "string", description: "Full http(s) URL, e.g. from web_search results." },
          start: { type: "integer", description: "Character offset to continue a long page." },
          page: { type: "integer", description: "PDFs only: 1-based page number to jump to." },
          as_image: { type: "boolean", description: "PDFs only: also attach an image of the page (requires page or defaults to page 1)." },
          max_chars: { type: "integer", description: "1000-20000, default 8000." },
        },
        required: ["url"],
      },
    },
    async run({ url, start, page, as_image, max_chars }) {
      return postJson("/web/fetch", { url, start, page, as_image, max_chars });
    },
  },

  execute_office_js: {
    risk: "destructive",
    schema: {
      description:
        "Escape hatch for anything the other tools can't do (conditional formatting, data validation, freeze panes, pivot-like summaries, hiding columns, etc.). The code is the BODY of an async function with `context` (Excel.RequestContext) and `Excel` in scope; it must `await context.sync()` before reading loaded properties and may `return` a JSON-serializable result. Example: `const ws = context.workbook.worksheets.getActiveWorksheet(); ws.freezePanes.freezeRows(1); await context.sync(); return 'ok';`",
      parameters: {
        type: "object",
        properties: {
          code: { type: "string", description: "JavaScript function body using the Office.js Excel API." },
          explanation: { type: "string", description: "One sentence for the user on what this code does." },
        },
        required: ["code"],
      },
    },
    async run({ code }) {
      const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor;
      const fn = new AsyncFunction("context", "Excel", code);
      return Excel.run(async (context) => {
        const result = await fn(context, Excel);
        await context.sync();
        return { result: result === undefined ? "done" : result };
      });
    },
  },
};

// ---------- importing from attached spreadsheets ----------
async function copySheetFromFile({ doc_id, sheet, new_sheet_name }) {
  const file = await postJson("/docs/file", { doc_id });
  if (file.error) return file;
  const src = sheet ? file.sheet_names.find((n) => n.toLowerCase() === String(sheet).toLowerCase()) : file.sheet_names[0];
  if (!src) return { error: `No sheet named "${sheet}". Sheets: ${file.sheet_names.join(", ")}` };
  return Excel.run(async (context) => {
    const before = context.workbook.worksheets;
    before.load("items/name");
    await context.sync();
    const existing = new Set(before.items.map((w) => w.name.toLowerCase()));
    const ids = context.workbook.insertWorksheetsFromBase64(file.base64, {
      sheetNamesToInsert: [src],
      positionType: Excel.WorksheetPositionType.end,
    });
    await context.sync();
    const ws = context.workbook.worksheets.getItem(ids.value[0]);
    ws.load("name");
    await context.sync();
    let wanted = new_sheet_name || (existing.has(src.toLowerCase()) ? null : src);
    if (wanted && wanted !== ws.name) {
      // Excel renames on clashes ("Sales (2)"); apply the requested name when it's free.
      if (!existing.has(wanted.toLowerCase())) ws.name = wanted.slice(0, 31);
    }
    ws.activate();
    const used = ws.getUsedRangeOrNullObject();
    used.load("address");
    ws.load("name");
    await context.sync();
    return {
      inserted_sheet: ws.name,
      from: `${file.name} › ${src}`,
      used_range: used.isNullObject ? null : used.address,
      formatting: file.formatting,
    };
  });
}

async function importValues({ doc_id, sheet, source_range, target_address, target_sheet, include_formulas }, ctx) {
  const data = await postJson("/docs/values", { doc_id, sheet, range: source_range, include_formulas: !!include_formulas });
  if (data.error) return data;
  const { values, formats, rows, cols } = data;
  const p = splitAddress(target_sheet, target_address || "A1");
  return Excel.run(async (context) => {
    let ws;
    if (p.sheet) {
      ws = context.workbook.worksheets.getItemOrNullObject(p.sheet);
      await context.sync();
      if (ws.isNullObject) ws = context.workbook.worksheets.add(p.sheet);
    } else ws = context.workbook.worksheets.getActiveWorksheet();
    ws.load("name");
    const anchor = ws.getRange(p.address || "A1").getCell(0, 0);
    const whole = anchor.getResizedRange(rows - 1, cols - 1);
    whole.load("address");
    // Snapshot for "Undo cell changes" on moderate imports.
    let snapshot = null;
    if (rows * cols <= 50000) {
      whole.load("formulas");
      snapshot = true;
    }
    await context.sync();
    if (snapshot) ctx?.undo?.push({ sheet: ws.name, address: whole.address.split("!").pop(), formulas: whole.formulas });

    const chunkRows = Math.max(1, Math.floor(20000 / cols));
    for (let r0 = 0; r0 < rows; r0 += chunkRows) {
      const n = Math.min(chunkRows, rows - r0);
      const rg = anchor.getOffsetRange(r0, 0).getResizedRange(n - 1, cols - 1);
      const part = values.slice(r0, r0 + n);
      if (include_formulas) rg.formulas = part;
      else rg.values = part;
      if (formats) rg.numberFormat = formats.slice(r0, r0 + n);
      await context.sync();
    }
    whole.format.autofitColumns();
    whole.load("values,rowIndex,columnIndex");
    await context.sync();
    const out = {
      imported: whole.address,
      from: `${data.name} › ${data.sheet}!${data.address}`,
      rows,
      columns: cols,
      preview: whole.values.slice(0, 5).map((r) => r.slice(0, 12)),
    };
    if (!snapshot) out.note = "Large import: 'Undo cell changes' isn't available for this one.";
    const errs = collectErrors(whole.values.slice(0, 2000), whole.rowIndex, whole.columnIndex);
    if (errs.length) out.errors = errs;
    return out;
  });
}

async function postJson(path, body) {
  const base = globalThis.ADDIN_BASE || "";
  const r = await fetch(base + path, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  return r.json();
}

// ---------- public API ----------
export function getToolDefinitions({ web = true } = {}) {
  return Object.entries(tools)
    .filter(([, t]) => web || !t.web)
    .map(([name, t]) => ({ type: "function", function: { name, ...t.schema } }));
}
export const toolDefinitions = getToolDefinitions();

export function isWebTool(name) {
  return Boolean(tools[name]?.web);
}

export function toolRisk(name, args) {
  const risk = tools[name]?.risk;
  return (typeof risk === "function" ? risk(args || {}) : risk) || "destructive";
}

export async function runTool(name, args, ctx) {
  const tool = tools[name];
  if (!tool) return { error: `Unknown tool '${name}'. Available: ${Object.keys(tools).join(", ")}` };
  try {
    const result = await tool.run(args || {}, ctx);
    return result;
  } catch (e) {
    const info = e?.debugInfo ? { code: e.code, location: e.debugInfo.errorLocation, statement: e.debugInfo.statement } : undefined;
    return { error: e?.message || String(e), ...(info ? { debug: info } : {}) };
  }
}

export function serializeResult(result) {
  let s = JSON.stringify(result);
  if (s === undefined) s = "null";
  if (s.length > MAX_RESULT_CHARS) s = s.slice(0, MAX_RESULT_CHARS) + `… [truncated ${s.length - MAX_RESULT_CHARS} chars — request a smaller range]`;
  return s;
}

// Restores snapshots captured by write_range / clear_range (values & formulas only).
export async function undoSnapshots(snapshots) {
  return Excel.run(async (context) => {
    for (const snap of [...snapshots].reverse()) {
      const ws = context.workbook.worksheets.getItem(snap.sheet);
      ws.getRange(snap.address).formulas = snap.formulas;
    }
    await context.sync();
  });
}

// Workbook context line attached to each user message (cheap, keeps prompt cache warm).
export async function workbookContext() {
  try {
    return await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getActiveWorksheet();
      ws.load("name");
      const used = ws.getUsedRangeOrNullObject(true);
      used.load("address");
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      const out = {
        active_sheet: ws.name,
        sheets: sheets.items.map((s) => s.name),
        selection: "(a chart or shape is selected, not cells)",
        selection_size: "0x0",
        used_range: used.isNullObject ? "(empty sheet)" : used.address,
      };
      try {
        // Throws when a chart/shape is selected instead of cells.
        const sel = context.workbook.getSelectedRange();
        sel.load("address,rowCount,columnCount");
        await context.sync();
        out.selection = sel.address;
        out.selection_size = `${sel.rowCount}x${sel.columnCount}`;
      } catch {
        /* keep the placeholder */
      }
      return out;
    });
  } catch {
    return null;
  }
}
