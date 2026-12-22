// The change of a workbook as the edits that would make it, for the checks of a save, which go by what it wrote: the
// rows put in and taken out of each sheet, and each cell that holds something else than it did.
import { columnLetters, formatA1, type ValueInput } from "@agentic-office/types";
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
import type { From, SheetEdit } from "../xlsx/edits.ts";
import type { RowMap } from "./book-rows.ts";

const NOWHERE: From = { file: "", lines: [], before: "", after: "" };

/** What a cell holds, as a line would type it; null for nothing. */
export function heldBy(c: CellModel | undefined): ValueInput {
  if (c === undefined) return null;
  if (c.formula !== null) return `=${c.formula.stored}`;
  switch (c.input.kind) {
    case "number":
      return c.input.n;
    case "text":
      return { text: c.input.s };
    case "bool":
      return c.input.b;
    default:
      return null;
  }
}
const same = (a: ValueInput, b: ValueInput): boolean => JSON.stringify(a) === JSON.stringify(b);

interface Gap {
  /** The old rows between two that stayed, and the new ones that stand there now. */
  readonly after: number;
  readonly old: readonly number[];
  readonly now: readonly number[];
  /** Rows more there now than there were. */
  readonly more: number;
}

function gaps(rows: RowMap, filled: ReadonlySet<number>): Gap[] {
  const kept: [number, number][] = [[0, 0], ...[...rows.now].toSorted(([a], [b]) => a - b)];
  return kept.slice(1).flatMap(([r, to], k): Gap[] => {
    const [r0, to0] = kept[k] ?? [0, 0];
    const more = to - to0 - (r - r0);
    if (more === 0) return [];
    const between = (from: number, end: number): number[] => Array.from({ length: Math.max(0, end - from - 1) }, (_, i) => from + i + 1);
    return [{ after: r0, old: between(r0, r), now: between(to0, to).filter((n) => filled.has(n)), more }];
  });
}

/** `was`: the sheet as it was, null for a new one. Addresses are those of the old sheet, as a folder's lines give them. */
export function editsOf(was: SheetModel | null, now: SheetModel, rows: RowMap): SheetEdit[] {
  const sheet = now.name;
  const filled = new Set(now.cells.rowNumbers().filter((r) => now.cells.row(r).some((c) => heldBy(c) !== null)));
  const moves: SheetEdit[] = [];
  const put = new Set<number>();
  for (const g of gaps(rows, filled)) {
    if (g.more < 0) {
      const first = g.old[0] ?? g.after + 1;
      moves.push({ kind: "delete", sheet, axis: "rows", first, last: first - g.more - 1, from: NOWHERE });
      continue;
    }
    const mine = g.now.slice(-g.more);
    mine.forEach((n) => put.add(n));
    const values = mine.map((n) =>
      Object.fromEntries(now.cells.row(n).flatMap((c) => (heldBy(c) === null ? [] : [[columnLetters(c.at.col), heldBy(c)]]))),
    );
    const blank = { header: null, formula: null, numberFormat: null, from: NOWHERE };
    moves.push({ kind: "insert", sheet, axis: "rows", after: g.old.at(-1) ?? g.after, count: g.more, values, ...blank });
  }
  const before = new Map([...rows.now].map(([r, to]) => [to, r] as const));
  let shift = 0;
  const sets: SheetEdit[] = [];
  for (const n of now.cells.rowNumbers()) {
    const old = before.get(n);
    if (old !== undefined) shift = n - old;
    if (put.has(n)) continue;
    for (const c of now.cells.row(n)) {
      const value = heldBy(c);
      const row = old ?? n - shift;
      if (value === null || same(value, heldBy(was?.cells.get(row, c.at.col)))) continue;
      const at = formatA1({ top: row, bottom: row, left: c.at.col, right: c.at.col }, null);
      sets.push({ kind: "set", sheet, at, value, expect: null, departure: false, from: NOWHERE });
    }
  }
  return [...moves, ...sets];
}
