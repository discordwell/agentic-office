// A sheet's regions told again after a few of its cells changed. The scan reads of a cell its column, its kind, its
// look and a few traits of its text, so where every changed row has these as it had them the scan finds the regions it
// found, and only the columns that a changed cell stands in are profiled anew. In a list of thousands of rows a changed
// value costs one column and not the sheet.
import type { CellModel, SheetModel, StyleTable } from "../sml/model.ts";
import { isHeading, isTextHeading, textOf, valueOf } from "./grid.ts";
import { typingKind } from "./grid-rows.ts";
import { LOOKED_AT, wholeOf } from "./numbered.ts";
import { TOTAL_LABEL } from "./scan.ts";

/** Past this many changed rows a sheet is scanned as a new one is. */
const MOST = 2_000;

/** One draft of a sheet with the styles its cells are read in. */
export interface SheetNow {
  readonly sheet: SheetModel;
  readonly styles: StyleTable;
}

/** Whether both tables number the same looks alike. */
function sameLooks(a: StyleTable, b: StyleTable): boolean {
  if (a === b) return true;
  return (
    a.classes.length === b.classes.length &&
    a.xfs.length === b.xfs.length &&
    a.xfs.every((x, k) => x.class === b.xfs[k]?.class) &&
    a.classes.every((c, k) => {
      const d = b.classes[k];
      return c.id === d?.id && c.font === d.font && c.fill === d.fill && c.numberFormat.code === d.numberFormat.code;
    })
  );
}

const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);

/** Whether a cell holds and shows the same in both drafts. */
export const sameCell = (a: CellModel, b: CellModel | undefined): boolean =>
  b !== undefined && a.xf === b.xf && a.role === b.role && a.formula?.stored === b.formula?.stored && same([a.input, a.cached], [b.input, b.cached]);

/** Whether the scan reads the same of a cell in both drafts, but for a whole number, which rows that count up are told by. */
function readsAlike(a: CellModel, b: CellModel, styles: StyleTable): boolean {
  if (a === b) return true;
  if (a.at.col !== b.at.col || a.xf !== b.xf || a.role !== b.role || a.formula?.stored !== b.formula?.stored || a.input.kind === "formula" !== (b.input.kind === "formula")) return false;
  const [s, t] = [textOf(a), textOf(b)];
  if ((s === null) !== (t === null) || (valueOf(a) === null) !== (valueOf(b) === null)) return false;
  if (s !== null && t !== null && (TOTAL_LABEL.test(s) !== TOTAL_LABEL.test(t) || s.endsWith(":") !== t.endsWith(":"))) return false;
  return typingKind(a, styles) === typingKind(b, styles) && isHeading(a, styles) === isHeading(b, styles) && isTextHeading(a, styles) === isTextHeading(b, styles) && (s === null) === (t === null);
}

/** Whether three cells side by side hold whole numbers that count up, as a header row of numbers does. */
function countsUp(cells: readonly CellModel[], styles: StyleTable): boolean {
  let run = 0;
  let last: { readonly col: number; readonly n: number } | null = null;
  for (const c of cells) {
    const n = wholeOf(c, styles);
    run = n === null ? 0 : last !== null && last.col === c.at.col - 1 && last.n === n - 1 ? run + 1 : 1;
    last = n === null ? null : { col: c.at.col, n };
    if (run >= 3) return true;
  }
  return false;
}

/** The rows that differ between two drafts of a sheet whose regions lie alike in both; null where they may not. */
export function rowsBetween(was: SheetNow, now: SheetNow): readonly number[] | null {
  const [a, b] = [was.sheet, now.sheet];
  const rows = b.cells.rowNumbers();
  const before = a.cells.rowNumbers();
  if (a.kind !== b.kind || a.key !== b.key || a.name !== b.name || rows.length !== before.length) return null;
  const out: number[] = [];
  for (let k = 0; k < rows.length; k++) {
    const r = rows[k] as number;
    if (before[k] !== r) return null;
    if (a.cells.row(r) === b.cells.row(r)) continue;
    out.push(r);
    if (out.length > MOST) return null;
  }
  if (!sameLooks(was.styles, now.styles) || !same(a.merges, b.merges)) return null;
  const shape = (s: SheetModel): unknown => s.tables.map((t) => [t.name, t.range, t.header, t.totals, t.columns.map((c) => c.name)]);
  if (!same(shape(a), shape(b))) return null;
  for (const r of out) {
    const [x, y] = [a.cells.row(r), b.cells.row(r)];
    if (x.length !== y.length || !x.every((c, k) => readsAlike(c, y[k] as CellModel, now.styles))) return null;
    // A row of numbers that count up heads a table by them, and by those that stand first in the rows under it.
    for (let up = Math.max(1, r - LOOKED_AT); up <= r; up++)
      if (countsUp(a.cells.row(up), was.styles) || countsUp(b.cells.row(up), now.styles)) return null;
  }
  return out;
}
