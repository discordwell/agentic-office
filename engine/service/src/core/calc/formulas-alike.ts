// Whether two states of a workbook hold the same formulas in the same cells, and names and tables that say the same: then
// whatever hangs on the formulas alone is the same of both.
import { rowOf, type CellRows, type SheetModel, type WorkbookModel } from "../sml/index.ts";

const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);

const besideOf = (m: WorkbookModel): unknown => [
  m.names.map((n) => [n.name, n.scope, n.formula]),
  m.sheets.map((s) => [s.key, s.name, s.tables.map((t) => [t.name, t.range, t.header, t.totals, t.columns.map((c) => c.name)])]),
];

/** The formulas of a piece that lay their answers over other cells, as the file has them. */
const laying = (p: CellRows): unknown => [...(p.columns?.formulas ?? [])].filter(([, f]) => f.t === "array" || f.t === "dataTable");

function pieceAlike(a: CellRows, b: CellRows): boolean {
  if (a === b) return true;
  const [x, y] = [a.columns, b.columns];
  if (x === undefined || y === undefined || a.forms === undefined || b.forms === undefined) return false;
  if (x.formulas.size !== y.formulas.size || a.forms.size !== b.forms.size || !same(laying(a), laying(b))) return false;
  for (const [form, own] of a.forms) {
    const other: readonly number[] | undefined = b.forms.get(form);
    if (other === undefined || other.length !== own.length) return false;
    for (const [k, n] of own.entries()) {
      const m = other[k] ?? -1;
      if (x.cols[n] !== y.cols[m] || rowOf(x, n) !== rowOf(y, m)) return false;
    }
  }
  return true;
}

const sheetAlike = (a: SheetModel, b: SheetModel | undefined): boolean =>
  b !== undefined && (a.cells === b.cells || (a.cells.parts.length === b.cells.parts.length && a.cells.parts.every((p, k) => pieceAlike(p, b.cells.parts[k] as CellRows))));

export const formulasAlike = (a: WorkbookModel, b: WorkbookModel): boolean =>
  a.sheets.length === b.sheets.length && same(besideOf(a), besideOf(b)) && a.sheets.every((s, k) => sheetAlike(s, b.sheets[k]));
