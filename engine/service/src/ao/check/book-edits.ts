// The change of a workbook as the edits that would make it, for the checks of a save, which go by what it wrote: the
// rows put in and taken out of each sheet, and each cell that holds something else than it did.
import { columnLetters, formatA1, type ValueInput } from "@agentic-office/types";
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
import { anchored } from "../xlsx/changed.ts";
import type { From, SheetEdit } from "../xlsx/edits.ts";
import type { LineMap } from "./book-rows.ts";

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
const same = (a: ValueInput, b: ValueInput): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);

interface Gap {
  /** The old rows between two that stayed, and the new ones that stand there now. */
  readonly after: number;
  readonly old: readonly number[];
  readonly now: readonly number[];
  /** How much further down the row above stands now, and the last row that the gap now has. */
  readonly down: number;
  readonly last: number;
  /** Rows more there now than there were. */
  readonly more: number;
}

function gaps(rows: LineMap, filled: ReadonlySet<number>): Gap[] {
  const kept: [number, number][] = [[0, 0], ...[...rows.now].toSorted(([a], [b]) => a - b)];
  return kept.slice(1).flatMap(([r, to], k): Gap[] => {
    const [r0, to0] = kept[k] ?? [0, 0];
    const more = to - to0 - (r - r0);
    if (more === 0) return [];
    const between = (from: number, end: number): number[] => Array.from({ length: Math.max(0, end - from - 1) }, (_, i) => from + i + 1);
    return [{ after: r0, old: between(r0, r), now: between(to0, to).filter((n) => filled.has(n)), down: to0 - r0, last: to - 1, more }];
  });
}

/** The columns put in and taken out, by where those that stayed stand. */
function columnMoves(sheet: string, cols: LineMap): SheetEdit[] {
  if (!cols.moved) return [];
  const kept: [number, number][] = [[0, 0], ...[...cols.now].toSorted(([a], [b]) => a - b)];
  return kept.slice(1).flatMap(([c, to], k): SheetEdit[] => {
    const [c0, to0] = kept[k] ?? [0, 0];
    const more = to - to0 - (c - c0);
    if (more === 0) return [];
    if (more < 0) return [{ kind: "delete", sheet, axis: "cols", first: c0 + 1, last: c0 - more, from: NOWHERE }];
    const none = { values: null, header: null, formula: null, numberFormat: null, from: NOWHERE };
    return [{ kind: "insert", sheet, axis: "cols", after: c - 1, count: more, ...none }];
  });
}

/** A column of the new sheet that was put in, as its insert's own lines name it; null for one that was there. */
function columnPut(col: number, moves: readonly SheetEdit[]): { readonly col: number; readonly after: number } | null {
  for (const m of moves) {
    if (m.kind !== "insert" || m.axis !== "cols") continue;
    const from = anchored(m.after, "cols", moves);
    if (col > from && col <= from + m.count) return { col: col - from + m.after, after: m.after };
  }
  return null;
}

/** `was`: the sheet as it was, null for a new one. Addresses are those of the old sheet, as a folder's lines give them. */
export function editsOf(was: SheetModel | null, now: SheetModel, rows: LineMap, cols: LineMap = { now: new Map(), moved: false }): SheetEdit[] {
  const sheet = now.name;
  const colWas = new Map([...cols.now].map(([c, to]) => [to, c] as const));
  const filled = new Set(now.cells.rowNumbers().filter((r) => now.cells.row(r).some((c) => heldBy(c) !== null)));
  const moves: SheetEdit[] = columnMoves(sheet, cols);
  const before = new Map([...rows.now].map(([r, to]) => [to, r] as const));
  const put = new Set<number>();
  for (const g of gaps(rows, filled)) {
    if (g.more < 0) {
      const first = g.old[0] ?? g.after + 1;
      moves.push({ kind: "delete", sheet, axis: "rows", first, last: first - g.more - 1, from: NOWHERE });
      continue;
    }
    // The last that hold something are the rows put in, where they stand; the blank ones around them were there.
    const first = Math.min(g.now.slice(-g.more)[0] ?? g.last, g.last - g.more + 1);
    const mine = Array.from({ length: g.more }, (_, k) => first + k);
    mine.forEach((n) => put.add(n));
    for (const n of g.now) if (n >= first + g.more) before.set(n, n - g.down - g.more);
    const values = mine.map((n) =>
      Object.fromEntries(now.cells.row(n).flatMap((c) => (heldBy(c) === null ? [] : [[columnLetters(c.at.col), heldBy(c)]]))),
    );
    const blank = { header: null, formula: null, numberFormat: null, from: NOWHERE };
    moves.push({ kind: "insert", sheet, axis: "rows", after: first - 1 - g.down, count: g.more, values, ...blank });
  }
  let shift = 0;
  const sets: SheetEdit[] = [];
  for (const n of now.cells.rowNumbers()) {
    const old = before.get(n);
    if (old !== undefined) shift = n - old;
    if (put.has(n)) continue;
    for (const c of now.cells.row(n)) {
      const value = heldBy(c);
      const row = old ?? n - shift;
      const put = columnPut(c.at.col, moves);
      const col = put?.col ?? colWas.get(c.at.col) ?? c.at.col;
      if (value === null || (put === null && same(value, heldBy(was?.cells.get(row, col))))) continue;
      const at = formatA1({ top: row, bottom: row, left: col, right: col }, null);
      const under = put === null ? {} : { under: { axis: "cols" as const, after: put.after } };
      sets.push({ kind: "set", sheet, at, value, expect: null, departure: false, ...under, from: NOWHERE });
    }
  }
  return [...moves, ...sets];
}
