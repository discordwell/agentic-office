// The calculation's cell keys and value texts. A key is "sheetKey!A1", as the Calculator seam names cells.
import type { CellValue, EngineValue } from "@agentic-office/contracts";
import { columnLetters, columnNumber, type CellAt, type SheetKey } from "@agentic-office/types";
import { escapeText } from "../xml/index.ts";
import { cellsOfRows, type CellModel, type CellStore, type SheetModel, type WorkbookModel } from "../sml/index.ts";

export function keyOf(at: CellAt): string {
  return `${String(at.sheet)}!${columnLetters(at.col)}${at.row}`;
}

const KEY = /^(\d+)!([A-Z]+)(\d+)$/u;

export function cellOfKey(key: string): CellAt | null {
  const m = KEY.exec(key);
  if (m === null) return null;
  return { sheet: Number(m[1]) as SheetKey, row: Number(m[3]), col: columnNumber(m[2] ?? "") };
}

export function sheetOf(model: WorkbookModel, key: SheetKey): SheetModel | undefined {
  return model.sheets.find((s) => s.key === key);
}

/** Every cell of the model, sheet by sheet in tab order. */
export function* allCells(model: WorkbookModel): Iterable<CellModel> {
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) yield c;
}

const IN_ROW = new WeakMap<readonly CellModel[], readonly CellModel[]>();
const IN_SHEET = new WeakMap<CellStore, readonly CellModel[]>();
const NONE: readonly CellModel[] = [];

/** Every formula cell of the model, in the order of allCells. A draft shares the rows a write left with the one before. */
export function formulaCells(model: WorkbookModel): readonly CellModel[] {
  const of = model.sheets.map((s) => {
    const had = IN_SHEET.get(s.cells);
    if (had !== undefined) return had;
    const out: CellModel[] = [];
    for (const r of s.cells.rowNumbers()) {
      const row = s.cells.row(r);
      let own = IN_ROW.get(row);
      if (own === undefined) {
        own = row.some((c) => c.formula !== null) ? row.filter((c) => c.formula !== null) : NONE;
        IN_ROW.set(row, own);
      }
      for (const c of own) out.push(c);
    }
    IN_SHEET.set(s.cells, out);
    return out;
  });
  return of.length === 1 ? (of[0] ?? NONE) : of.flat();
}

/** The workbook with other cells in the place of some. */
export function withCells(model: WorkbookModel, changed: ReadonlyMap<CellModel, CellModel>): WorkbookModel {
  if (changed.size === 0) return model;
  const on = new Set([...changed.keys()].map((c) => c.at.sheet));
  const sheets = model.sheets.map((s) => {
    if (!on.has(s.key)) return s;
    const rows = s.cells.rowNumbers().map((r) => {
      const row = s.cells.row(r);
      return [r, row.some((c) => changed.has(c)) ? row.map((c) => changed.get(c) ?? c) : row] as const;
    });
    return { ...s, cells: cellsOfRows(new Map(rows)) };
  });
  return { ...model, sheets };
}

const XSTRING_ESCAPE = /_x[0-9A-Fa-f]{4}_/gu;
// ST_Xstring (ECMA-376 Part 1): a control character that XML 1.0 cannot carry is written _xHHHH_, and a literal
// _xHHHH_ in the text gets _x005F_ before it, so readers that decode the escapes read the text back. Every
// character but those XML 1.0 carries; \r, which it carries as a line end, is escaped on its own below.
const CONTROL = /[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;

/** Text for a <v> or <t> element: XML-escaped, with Excel's escapes for what XML cannot hold. */
export function xstring(s: string): string {
  const escaped = s
    .replace(XSTRING_ESCAPE, (m) => `_x005F${m}`)
    .replace(CONTROL, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
    .replace(/\r/gu, "_x000D_");
  return escapeText(escaped);
}

/** xml:space="preserve" when the text begins or ends with white space, which a reader may otherwise drop. */
export function spaceAttr(s: string): string {
  return /^\s|\s$/u.test(s) ? ' xml:space="preserve"' : "";
}

/** A value's t attribute and <v> text, as a formula cell or a spill member holds it. Blank has none. */
export function valueXml(v: CellValue): { readonly t: string | null; readonly v: string } {
  switch (v.kind) {
    case "number":
      return { t: null, v: Object.is(v.n, -0) ? "0" : String(v.n) };
    case "text":
      return { t: "str", v: xstring(v.s) };
    case "bool":
      return { t: "b", v: v.b ? "1" : "0" };
    case "error":
      return { t: "e", v: v.e };
  }
}

/**
 * Whether the engine's value is the stored one: numbers within a relative 1e-9 or an absolute 1e-12, text, booleans
 * and errors exactly, and a blank equal to a stored empty text or 0.
 */
export function sameValue(engine: EngineValue | undefined, stored: CellValue | null): boolean {
  if (engine === undefined || stored === null) return false;
  if (engine.kind === "blank")
    return (
      (stored.kind === "text" && stored.s === "") || (stored.kind === "number" && stored.n === 0)
    );
  if (engine.kind !== stored.kind) return false;
  switch (engine.kind) {
    case "number": {
      const s = (stored as { n: number }).n;
      const d = Math.abs(engine.n - s);
      return d <= 1e-12 || d <= 1e-9 * Math.max(Math.abs(engine.n), Math.abs(s));
    }
    case "text":
      return engine.s === (stored as { s: string }).s;
    case "bool":
      return engine.b === (stored as { b: boolean }).b;
    case "error":
      return engine.e === (stored as { e: string }).e;
  }
}

/** An engine value as a cell value: blank reads as an empty text, as Excel shows an empty result. */
export function asCellValue(v: EngineValue): CellValue {
  return v.kind === "blank" ? { kind: "text", s: "" } : v;
}
