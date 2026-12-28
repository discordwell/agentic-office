// Which rows of a sheet a change of its rows did more to than move: every other holds the cells it held, each formula
// reads what it read, and nothing is left to look at in it. It is found out from the two states as they were read, for a
// list of a hundred thousand rows by the numbers of its cells and the forms of its formulas.
import type { SheetKey } from "@agentic-office/types";
import { tokenizeFormula, type FormulaForm } from "../formula/index.ts";
import type { SheetModel, WorkbookModel } from "./model.ts";
import { rowsApartMoved, type Apart } from "./store.ts";

/** Where a row is after a change of rows, none over another that it stood under; null for one that is gone. */
export type Through = (row: number) => number | null;

/** A row that the formulas of a form name: with a $ the row itself, else so many from the formula's own. */
interface Named {
  /** Null for a reference that no change of a sheet moves, as one into another workbook. */
  readonly sheet: SheetKey | null;
  readonly abs: boolean;
  readonly n: number;
}

/** The rows a form names; null where its text does not tell them one by one. */
function namedBy(form: FormulaForm, host: SheetKey, keyOf: (name: string) => SheetKey | null): readonly Named[] | null {
  const t = form.parsed ? tokenizeFormula(form.stored) : null;
  if (t?.ok !== true) return null;
  const out: Named[] = [];
  for (const k of t.tokens.list) {
    if (k.kind !== "ref" || k.target.kind === "cols") continue;
    const p = k.prefix;
    if (p?.last != null) return null;
    const sheet = p === null ? host : p.book !== null || p.first === null ? null : keyOf(p.first);
    const g = k.target;
    const rows = g.kind === "cell" ? [g.a.row] : g.kind === "area" ? [g.a.row, g.b.row] : g.kind === "rows" ? [g.a, g.b] : [];
    for (const { n, abs } of rows) out.push({ sheet, abs, n: abs ? n : n - form.at.row });
  }
  return out;
}

/**
 * Of two states of a sheet of `book`, the older workbook, the rows that the other does not hold as the change leaves them.
 * `to`: where the rows of each sheet are after it; null for a sheet of which more than rows changed.
 */
export function rowsMoved(was: SheetModel, now: SheetModel, book: WorkbookModel, to: (sheet: SheetKey) => Through | null): Apart {
  const own = to(was.key);
  if (own === null) return { was: was.cells.rowNumbers(), now: now.cells.rowNumbers() };
  const keys = new Map(book.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  const keyOf = (name: string): SheetKey | null => keys.get(name.toLowerCase()) ?? null;
  const forms = new Map<FormulaForm, readonly Named[] | null>();
  const lines = new Map<SheetKey, Through | null>();
  const through = (sheet: SheetKey): Through | null => {
    let had = lines.get(sheet);
    if (had === undefined) lines.set(sheet, (had = to(sheet)));
    return had;
  };
  return rowsApartMoved(was.cells, now.cells, own, (form, row, at) => {
    let named = forms.get(form);
    if (named === undefined) forms.set(form, (named = namedBy(form, was.key, keyOf)));
    return named !== null && named.every(({ sheet, abs, n }) => {
      const line = abs ? n : row + n;
      const is = sheet === null ? line : (through(sheet)?.(line) ?? null);
      return is === (abs ? n : at + n);
    });
  });
}
