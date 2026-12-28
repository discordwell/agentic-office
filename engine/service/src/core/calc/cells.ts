// The calculation's cell keys and value texts. A key is "sheetKey!A1", as the Calculator seam names cells.
import type { CellValue, EngineValue } from "@agentic-office/contracts";
import { columnLetters, columnNumber, type CellAt, type SheetKey } from "@agentic-office/types";
import { escapeText } from "../xml/index.ts";
import { formulasOfKind, cellsShown, eachPart, HOLDS, HOLDS_BITS, once, withSheets, type CellModel, type CellRows, type SheetModel, type WorkbookModel } from "../sml/index.ts";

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

/** The formula cells of a piece of a sheet, in order. */
const formulasIn = (p: CellRows): readonly CellModel[] =>
  once(p, "formulas", [], () => {
    const { columns } = p;
    if (columns !== undefined && p.cell !== undefined) return [...columns.formulas.keys()].sort((x, y) => x - y).map((n) => p.cell?.(n) as CellModel);
    return p.rowNumbers().flatMap((r) => p.row(r).filter((c) => c.formula !== null));
  });

export const formulasOf = ({ cells }: SheetModel): readonly CellModel[] => cells.parts.flatMap(formulasIn);

/** Every formula cell of the model, in the order of allCells: as many objects, so a pass that a form answers goes by forms. */
export const formulaCells = (model: WorkbookModel): readonly CellModel[] =>
  model.sheets.flatMap(formulasOf);

/** The formula cells whose answer may lie over other cells: arrays and spills, one cell wide or more. */
export const spillingCells = (model: WorkbookModel): readonly CellModel[] => model.sheets.flatMap((s) => s.cells.parts.flatMap((p) => formulasOfKind(p, "array")));

/** The formula cells that call one of the functions `of`, which has the one name `what` wherever it is asked with. */
export const cellsCalling = (model: WorkbookModel, what: string, of: ReadonlySet<string>): readonly CellModel[] =>
  model.sheets.flatMap((s) =>
    eachPart(s.cells, what, [], (p) => {
      const calls = (functions: readonly string[]): boolean => functions.some((f) => of.has(f));
      if (p.forms === undefined || p.cell === undefined) return formulasIn(p).filter((c) => calls(c.formula?.functions ?? []));
      const places = [...p.forms].flatMap(([form, own]) => (calls(form.functions) ? own : []));
      return places.sort((x, y) => x - y).map((n) => p.cell?.(n) as CellModel);
    }).flat(),
  );

/** The formula cells the file stores no value for. */
export const cellsWithout = (model: WorkbookModel): readonly CellModel[] =>
  model.sheets.flatMap((s) =>
    eachPart(s.cells, "with no value", [], (p) => {
      const { columns } = p;
      if (columns === undefined || p.cell === undefined) return formulasIn(p).filter((c) => c.cached === null);
      const holds = (n: number): number => (columns.kinds[n] ?? 0) & HOLDS_BITS;
      const own = [...columns.formulas.keys()].filter((n) => holds(n) === HOLDS.nothing || holds(n) === HOLDS.shared);
      return own.sort((x, y) => x - y).flatMap((n) => p.cell?.(n) ?? []).filter((c) => c.cached === null);
    }).flat(),
  );

/** The workbook with other cells in the place of some. */
export function withCells(model: WorkbookModel, changed: ReadonlyMap<CellModel, CellModel>): WorkbookModel {
  if (changed.size === 0) return model;
  const others = new Map([...changed.values()].map((c) => [keyOf(c.at), c] as const));
  const on = new Set([...changed.keys()].map((c) => c.at.sheet));
  return withSheets(model, model.sheets.map((s) => (on.has(s.key) ? withOthers(s, others) : s)));
}

/** The sheet with these cells, by their keys, in the place of its own. */
export function withOthers(s: SheetModel, others: ReadonlyMap<string, CellModel>): SheetModel {
  const { cells } = s;
  const as = (c: CellModel): CellModel => others.get(keyOf(c.at)) ?? c;
  const store = cellsShown(cells, {
    count: cells.count,
    rowNumbers: () => cells.rowNumbers(),
    row: (r) => cells.row(r).map(as),
    get: (r, c) => {
      const cell = cells.get(r, c);
      return cell === undefined ? undefined : as(cell);
    },
  });
  return { ...s, cells: store };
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
