// The line arithmetic every holder shares. An insert moves every line at or past it and grows a span that crosses
// it; a span that ends just above it stays, and one that starts at it moves, unless rule 6 grows a span of exactly a
// region's data rows, the insert right after them or right under its header, at the first of them. A delete
// shrinks a span that keeps some of its lines and leaves null for one that keeps none. A span over the whole axis, a
// whole column under a row change, never moves.
import { MAX_COLS, MAX_ROWS, type Area } from "@agentic-office/types";
import type { LineChange } from "../formula/index.ts";

/** Rule 6: an insert right after the data rows first..last, or at the first under a header, grows every span of
 * exactly those rows. */
export interface Grow {
  readonly first: number;
  readonly last: number;
  /** The header row right above `first`: a span from it to `last` grows as one of the data rows does. */
  readonly header?: number;
  /** The columns the rows are written in: a span that shares none of them stays. */
  readonly cols?: readonly [number, number];
  /** The filter buttons over just these rows and their header take the new ones (DocPolicy.filterTakesRows). */
  readonly filter?: true;
}
/** One line change with rule 6's span when it applies. */
export interface Change extends LineChange {
  readonly grow: Grow | null;
}

const maxOf = (c: LineChange): number => (c.axis === "row" ? MAX_ROWS : MAX_COLS);

/** The first and last line a delete takes. */
export const deletedSpan = (c: LineChange): readonly [number, number] => [c.at, c.at - c.delta - 1];

export function isDeleted(c: LineChange, line: number): boolean {
  return c.delta < 0 && line >= c.at && line < c.at - c.delta;
}

/** Rows already there join the list above them (join.ts): the change is at the line past the sheet's last, where it
 * moves none, and grows the spans of `grow` alone. */
export const inPlace = (c: LineChange): boolean => c.delta > 0 && c.at > maxOf(c);
/** Where a change that moves no line is. */
export const NOWHERE: number = MAX_ROWS + 1;

/** Whether rule 6 grows the span a..b of the line before the change: "end" for an insert right after it, "top" for
 * one at its first line. */
export function grownBy(a: number, b: number, c: Change): "end" | "top" | null {
  if (c.grow === null || c.delta <= 0 || b !== c.grow.last) return null;
  if (a !== c.grow.first) return a === c.grow.header && (inPlace(c) || c.at === b + 1) ? "end" : null;
  return inPlace(c) || c.at === b + 1 ? "end" : c.at === a ? "top" : null;
}

/**
 * The change as a filter's range takes it: rows put in under a list, or typed there, join its buttons by their own line,
 * unless the host has the buttons grow with the list.
 */
export function forFilter<C extends Change>(c: C): C {
  if (c.grow === null || c.grow.filter === true) return c;
  const { header: _, ...grow } = c.grow;
  return { ...c, grow: inPlace(c) ? null : grow };
}

/** Whether the columns a..b are of those the change grows spans in: all of them, unless it names some. */
export const growsIn = (a: number, b: number, c: Change): boolean => {
  const cols = c.grow?.cols;
  return cols === undefined || (Math.min(a, b) <= cols[1] && Math.max(a, b) >= cols[0]);
};

/** A span of lines after the change, or null when a delete takes every line of it. */
export function shiftSpan(a: number, b: number, c: Change): readonly [number, number] | null {
  const max = maxOf(c);
  if (a === 1 && b === max) return [a, b];
  if (c.delta > 0) {
    const grows = grownBy(a, b, c);
    const na = a >= c.at && grows !== "top" ? a + c.delta : a;
    return na > max ? null : [na, Math.min(max, b >= c.at || grows !== null ? b + c.delta : b)];
  }
  const n = -c.delta;
  const end = c.at + n - 1;
  const na = a < c.at ? a : a > end ? a - n : c.at;
  const nb = b < c.at ? b : b > end ? b - n : c.at - 1;
  return na > nb ? null : [na, nb];
}

/** One line after the change, or null when a delete takes it. Rule 6 never moves a single line. */
export function shiftLine(n: number, c: LineChange): number | null {
  return shiftSpan(n, n, { ...c, grow: null })?.[0] ?? null;
}

/** A line after the change; a deleted line's place is the line the delete leaves there, as a view keeps a cell. */
export function keptLine(n: number, c: LineChange): number {
  return shiftLine(n, c) ?? Math.min(c.at, maxOf(c));
}

/** An area of the changed sheet after the change, or null when a delete takes all of it. */
export function shiftArea<A extends Area>(a: A, c: Change): A | null {
  if (c.axis === "row") {
    if (c.moves?.(a.left, a.right) === false) return a;
    const s = shiftSpan(a.top, a.bottom, growsIn(a.left, a.right, c) ? c : { ...c, grow: null });
    return s === null ? null : { ...a, top: s[0], bottom: s[1] };
  }
  const s = shiftSpan(a.left, a.right, c);
  return s === null ? null : { ...a, left: s[0], right: s[1] };
}

export const sameArea = (a: Area, b: Area): boolean =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/** The lines an area spans on the change's axis. */
export const spanOf = (a: Area, c: LineChange): readonly [number, number] =>
  c.axis === "row" ? [a.top, a.bottom] : [a.left, a.right];

/**
 * The change cuts the area: an insert strictly inside it, or a delete of some of its lines and not all. Such a
 * shared group is expanded first, and such an array or data table refuses the op (would_split_array).
 */
export function crosses(a: Area, c: LineChange): boolean {
  const [lo, hi] = spanOf(a, c);
  if (c.delta > 0) return c.at > lo && c.at <= hi;
  const [d0, d1] = deletedSpan(c);
  return d1 >= lo && d0 <= hi && !(d0 <= lo && d1 >= hi);
}

/** The change reaches the area: a line at or past the change's line lies in it. */
export function reaches(a: Area, c: LineChange): boolean {
  return spanOf(a, c)[1] >= c.at;
}

/** A cell's place after the change, or null when a delete takes it. */
export function shiftCell(
  at: { readonly row: number; readonly col: number },
  c: LineChange,
): { readonly row: number; readonly col: number } | null {
  const line = shiftLine(c.axis === "row" ? at.row : at.col, c);
  if (line === null) return null;
  return c.axis === "row" ? { row: line, col: at.col } : { row: at.row, col: line };
}
