// The workbook writer: the core's starter, its one sheet renamed and a sheet added for each further one, each laid
// out (widths from the content, the header row frozen), then every cell placed by the cell writer with the shared
// strings and the styles it needs. Dates are serials under a date format, so Excel and LibreOffice read them as
// dates; a date the serials cannot hold is written as its text.
import type {
  OpenDocument,
  WorkbookCell,
  WorkbookSheet,
  WorkbookWritten,
} from "@agentic-office/contracts";
import type { SheetKey, XfIndex } from "@agentic-office/types";
import {
  DEFAULT_LIMITS,
  openPackage,
  replaceParts,
  savePackage,
  type PartEdit,
} from "../core/opc/index.ts";
import { renamedBook } from "../core/sheet-ops/tabs/book.ts";
import {
  addSheetEdits,
  StringTable,
  StyleWriter,
  writeCells,
  type CellChange,
  type CellContent,
} from "../core/sheet-write/index.ts";
import { layoutEdit } from "../core/sheet-write/layout.ts";
import { readWorkbook, type WorkbookModel } from "../core/sml/index.ts";
import { xlsxStarter } from "../core/starters/xlsx.ts";
import { sheetNames } from "./names.ts";
import { serialOfDate, serialOfInstant } from "./serial.ts";

/** Excel's grid (ECMA-376 Part 1). */
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
const MIN_WIDTH = 8;
const MAX_WIDTH = 60;
const DATE = "yyyy-mm-dd";
const DATETIME = "yyyy-mm-dd hh:mm:ss";

interface Xfs {
  readonly header: XfIndex;
  readonly date: XfIndex;
  readonly datetime: XfIndex;
}

function contentOf(
  cell: WorkbookCell,
): { content: CellContent; dated: "date" | "datetime" | null } | null {
  switch (cell.type) {
    case "empty":
      return null;
    case "text":
      return { content: { kind: "text", s: cell.value }, dated: null };
    case "number":
      return { content: { kind: "number", n: cell.value }, dated: null };
    case "boolean":
      return { content: { kind: "bool", b: cell.value }, dated: null };
    case "date":
    case "datetime": {
      const n = cell.type === "date" ? serialOfDate(cell.value) : serialOfInstant(cell.value);
      return n === null
        ? { content: { kind: "text", s: cell.value }, dated: null }
        : { content: { kind: "number", n }, dated: cell.type };
    }
  }
}

/** How many characters a cell takes in the default font, roughly: its text's longest line, a date 10, a datetime 19. */
function lengthOf(cell: WorkbookCell): number {
  switch (cell.type) {
    case "empty":
      return 0;
    case "text":
      return Math.max(...cell.value.split("\n").map((l) => l.length));
    case "number":
      return String(cell.value).length;
    case "boolean":
      return 5;
    case "date":
      return DATE.length;
    case "datetime":
      return DATETIME.length;
  }
}

function widthsOf(sheet: WorkbookSheet): Map<number, number> {
  const out = new Map<number, number>();
  sheet.columns.forEach((c, i) => {
    let longest = c.header.length;
    for (const row of sheet.rows)
      longest = Math.max(longest, lengthOf(row[i] ?? { type: "empty" }));
    out.set(i + 1, Math.min(MAX_WIDTH, Math.max(MIN_WIDTH, longest + 2)));
  });
  return out;
}

function changesOf(sheet: WorkbookSheet, key: SheetKey, xfs: Xfs): CellChange[] {
  const out: CellChange[] = sheet.columns.map((c, i) => ({
    at: { sheet: key, row: 1, col: i + 1 },
    content: { kind: "text", s: c.header },
    xf: xfs.header,
  }));
  sheet.rows.forEach((row, r) => {
    row.forEach((cell, i) => {
      const c = contentOf(cell);
      if (c === null) return;
      const change: CellChange = { at: { sheet: key, row: r + 2, col: i + 1 }, content: c.content };
      out.push(c.dated === null ? change : { ...change, xf: xfs[c.dated] });
    });
  });
  return out;
}

function model(doc: OpenDocument): WorkbookModel {
  const read = readWorkbook(doc);
  if (!read.ok) throw new RangeError(`the starter does not read: ${read.refusal.detail}`);
  return read.model;
}

function replaced(doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument {
  const next = replaceParts(doc, edits);
  if (!next.ok) throw new RangeError(`the starter does not take an edit: ${next.refusal.detail}`);
  return next.doc;
}

/** The starter with one worksheet per name, in order. */
function withSheets(names: readonly string[]): OpenDocument {
  const opened = openPackage(xlsxStarter(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new RangeError(`the starter does not open: ${opened.refusal.detail}`);
  let doc = opened.doc;
  let m = model(doc);
  const first = m.sheets[0];
  if (first !== undefined && names[0] !== undefined && first.name !== names[0])
    doc = replaced(doc, renamedBook(doc, m, first.key, names[0]));
  for (const name of names.slice(1)) {
    m = model(doc);
    const last = m.sheets.at(-1);
    doc = replaced(doc, addSheetEdits(doc, m, name, last?.key ?? null).edits);
  }
  return doc;
}

function tooBig(sheets: readonly WorkbookSheet[]): WorkbookWritten | null {
  for (const s of sheets) {
    if (s.rows.length + 1 > MAX_ROWS)
      return {
        ok: false,
        refusal: {
          refused: "too_many_rows",
          detail: `${s.name} has ${s.rows.length} rows; a sheet holds ${MAX_ROWS - 1}`,
        },
      };
    // A loop, not Math.max(...rows): a spread of about 125,000 arguments overflows V8's call stack.
    let width = s.columns.length;
    for (const r of s.rows) width = Math.max(width, r.length);
    if (width > MAX_COLS)
      return {
        ok: false,
        refusal: {
          refused: "too_many_columns",
          detail: `${s.name} has ${width} columns; a sheet holds ${MAX_COLS}`,
        },
      };
  }
  return null;
}

export function writeWorkbook(sheets: readonly WorkbookSheet[]): WorkbookWritten {
  const big = tooBig(sheets);
  if (big !== null) return big;
  const list = sheets.length === 0 ? [{ name: "Sheet1", columns: [], rows: [] }] : sheets;
  let doc = withSheets(sheetNames(list.map((s) => s.name)));
  let m = model(doc);
  doc = replaced(
    doc,
    list.map((s, i) => {
      const sheet = m.sheets[i];
      if (sheet === undefined) throw new RangeError(`sheet ${i} was not added`);
      return layoutEdit(doc, sheet, widthsOf(s), { rows: 1, cols: 0 });
    }),
  );
  m = model(doc);
  const strings = new StringTable(doc, m);
  const styles = new StyleWriter(doc, m);
  const base = 0 as XfIndex;
  const xfs: Xfs = {
    header: styles.withProps(base, { bold: true }),
    date: styles.withProps(base, { numberFormat: DATE }),
    datetime: styles.withProps(base, { numberFormat: DATETIME }),
  };
  const changes = list.flatMap((s, i) => {
    const key = m.sheets[i]?.key;
    if (key === undefined) throw new RangeError(`sheet ${i} was not added`);
    return changesOf(s, key, xfs);
  });
  const edits = [...writeCells(doc, m, changes, strings), strings.edit(), styles.edit()].filter(
    (e) => e !== null,
  );
  return { ok: true, bytes: savePackage(replaced(doc, edits)) };
}
