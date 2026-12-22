// The formula an insert gives its new column, in the numbers of the batch's start, where the new column's letter is
// also that of the column it moves. A reference to that letter names the new column, as a running balance's does to the
// row above, unless it takes in the cell the formula is in, on any row it fills: a cell that reads itself has no
// value, so then the letter is that of the column which stood there.
import type { InsertLines } from "@agentic-office/types";
import {
  printWith,
  refText,
  tokenizeFormula,
  translateFormula,
  type Corner,
  type RefToken,
} from "../formula/index.ts";
import { moveTarget } from "../formula/move.ts";
import type { Region, WorkbookModel } from "../sml/index.ts";
import { shiftStored, siteOf } from "./formulas.ts";
import { lineThrough } from "./plan.ts";
import type { Change } from "./span.ts";

type NewLines = Pick<InsertLines, "before" | "count">;

const isOwn = (n: number, ins: NewLines): boolean => n >= ins.before && n < ins.before + ins.count;

/** The columns a reference's corners name; none for a name, whole rows or what a delete broke. */
function columnsOf(t: RefToken): readonly number[] {
  const g = t.target;
  if (g.kind === "cell") return [g.a.col.n];
  if (g.kind === "area") return [g.a.col.n, g.b.col.n];
  return g.kind === "cols" ? [g.a.n, g.b.n] : [];
}

/** Whether a reference to the new column takes in the cell of its own row, on one of the rows the formula fills. */
function takesItself(t: RefToken, { first, last }: Region["data"]): boolean {
  const g = t.target;
  if (g.kind === "cols") return true;
  if (g.kind !== "cell" && g.kind !== "area") return false;
  const rows = g.kind === "cell" ? [g.a.row, g.a.row] : [g.a.row, g.b.row];
  for (let row = first; row <= last; row++) {
    const [a = row, b = row] = rows.map((c) => (c.abs ? c.n : c.n + row - first));
    if (Math.min(a, b) <= row && row <= Math.max(a, b)) return true;
  }
  return false;
}

/**
 * The references of a new column's formula, by their place among its tokens, that name the new column; none where the
 * letter is that of the column which stood there, or no reference names it. `sheet` is the insert's, by name.
 */
export function ownRefs(formula: string, sheet: string, ins: NewLines, block: Region): ReadonlySet<number> {
  const t = tokenizeFormula(formula.replace(/^=/u, ""));
  if (!t.ok) return new Set();
  const here = ({ prefix: p }: RefToken): boolean =>
    p === null || (p.book === null && p.last === null && p.first?.toLowerCase() === sheet.toLowerCase());
  const own = t.tokens.list.flatMap((k, at) =>
    k.kind === "ref" && here(k) && columnsOf(k).some((n) => isOwn(n, ins)) ? [{ k, at }] : [],
  );
  const stood = ins.before <= block.range.right;
  if (stood && own.some(({ k }) => takesItself(k, block.data))) return new Set();
  return new Set(own.map(({ at }) => at));
}

/**
 * The formula `moved`, which the batch's changes moved from `formula`, with its references at `own` read again from
 * `formula`, each corner where `place` has it. One that names a line the batch deletes stays as it was moved.
 */
function withOwn(
  formula: string,
  moved: string,
  own: ReadonlySet<number>,
  place: (n: number, axis: "row" | "col") => number | null,
): string {
  const [was, now] = [tokenizeFormula(formula), tokenizeFormula(moved)];
  if (own.size === 0 || !was.ok || !now.ok) return moved;
  const corner = (axis: "row" | "col", c: Corner): Corner | null => {
    const n = place(c.n, axis);
    return n === null ? null : { ...c, n };
  };
  return printWith(now.tokens, (_, at) => {
    const t = own.has(at) ? was.tokens.list[at] : undefined;
    if (t?.kind !== "ref") return null;
    const target = moveTarget(t.target, (axis, a, b) => {
      const [x, y] = [corner(axis, a), corner(axis, b)];
      return x === null || y === null ? null : [x, y];
    });
    return target === null || target === "same" ? null : refText(t.prefix, target);
  });
}

/**
 * The formula an insert gives its new column, written for the first data row of its block, as the batch leaves it at
 * the first of those rows it keeps, and that row; null for an insert that gives none. `book` is the workbook after the
 * batch's `changes`, which leave the first of the new columns at `left`.
 */
export function columnFormula(
  book: WorkbookModel,
  { insert, block }: { readonly insert: InsertLines | null; readonly block: Region | null },
  left: number,
  changes: readonly Change[],
): { readonly text: string; readonly row: number } | null {
  if (insert?.axis !== "cols" || insert.formula === undefined || block === null) return null;
  const { first, last } = block.data;
  const place = (n: number, axis: "row" | "col"): number | null => lineThrough(n, insert.sheet, axis, changes);
  let from = first;
  while (from <= last && place(from, "row") === null) from++;
  if (from > last) from = first;
  const written = insert.formula.replace(/^=/u, "");
  const col = insert.before;
  const formula = translateFormula(written, { row: first, col }, { row: from, col })?.text ?? written;
  const site = siteOf(book, insert.sheet);
  let moved = formula;
  for (const c of changes) {
    const r = shiftStored(moved, site, c);
    if (r.ok) moved = r.text;
  }
  const sheet = book.sheets.find((s) => s.key === insert.sheet)?.name ?? "";
  const text = withOwn(formula, moved, ownRefs(written, sheet, insert, block), (n, axis) =>
    axis === "col" && isOwn(n, insert) ? left + n - insert.before : place(n, axis),
  );
  return { text, row: place(from, "row") ?? from };
}
