// A table's columns' widths and the room beside their words, as a PDF draws them, so that Word sets each column's words
// where the PDF does. A column's sides are the rules the page draws down the table, where it draws them; else the
// sides of the fills its cells draw (a shaded head row's); else a side the words' alignment puts: a margin past the
// words of a column set right, a margin before those of a column set left, else midway between two columns' words.
// The margin is the least room between a drawn side and the words beside it, no more than Word's own, and no more than
// half the room between two columns' words where no side is drawn; it is smaller where a column's widest line would
// fill its cell to the last point, as a browser's columns are, since Word then breaks a word of it over two lines.
import type { CellAlign } from "./types.ts";

export interface Span {
  readonly x0: number;
  readonly x1: number;
}

/** Word's own cell margins, 5.4 pt a side: the room between two columns' words a table's line need not name. */
export const WORD_GUTTER = 10.8;
/** A drawn side counts as the table's outer side within this many points of its words. */
const OUTER = 12;
/** Points within which words' sides line up. */
const LINED_UP = 1;

/** How a column's lines stand: lined up on the left, or on the right where most lines are, else centred. */
export function alignOf(lines: readonly Span[]): CellAlign {
  if (lines.length < 2) return "left";
  const x0 = Math.min(...lines.map((l) => l.x0));
  const x1 = Math.max(...lines.map((l) => l.x1));
  const lefts = lines.filter((l) => l.x0 - x0 <= LINED_UP).length;
  const rights = lines.filter((l) => x1 - l.x1 <= LINED_UP).length;
  if (rights > lefts && rights >= 0.6 * lines.length) return "right";
  return lefts >= 0.6 * lines.length ? "left" : rights >= 0.6 * lines.length ? "right" : "centre";
}

/**
 * How a cell's lines stand in their column, whose words span `box` and stand as `column`: against its left, its right
 * or centred in it; as the column where they span it all, or stand neither way.
 */
export function cellAlign(lines: readonly Span[], box: Span, column: CellAlign): CellAlign {
  if (lines.length === 0) return column;
  const left = lines.every((l) => l.x0 - box.x0 <= LINED_UP);
  const right = lines.every((l) => box.x1 - l.x1 <= LINED_UP);
  const mid = (box.x0 + box.x1) / 2;
  const centred = lines.every((l) => Math.abs((l.x0 + l.x1) / 2 - mid) <= LINED_UP);
  if (left && right) return column;
  return right ? "right" : left ? "left" : centred ? "centre" : column;
}

const half = (v: number): number => Math.round(v * 2) / 2;

/** What a cell leaves beside its widest line, in points: a line is measured by its ink, and its letters take more. */
const SPARE = 2;

/** The room a cell's margins make, both sides together: `margin` a side, or less where a column's widest line needs it. */
function gutterOf(margin: number, widths: readonly number[], lines: readonly (readonly Span[])[]): number {
  // A line wider than its column by more than rounding is one of a cell merged over the next.
  const room = widths.flatMap((w, j) => (lines[j] ?? []).map((l) => w - (l.x1 - l.x0)).filter((r) => r > -SPARE));
  return Math.max(0, Math.min(Math.round(4 * margin) / 2, Math.floor(2 * (Math.min(...room) - SPARE)) / 2));
}

/** How wide a column with no words is taken to be at a table's side, in points. */
const EMPTY = 36;

/** Where a column with no words stands: the middle of its share of the room between the columns with words beside it. */
function emptyAt(words: readonly (Span | null)[], j: number): Span {
  const from = words.slice(0, j).findLastIndex((w) => w !== null);
  const next = words.findIndex((w, k) => k > j && w !== null);
  const empty = (next < 0 ? words.length : next) - from - 1;
  const [left, right] = [words[from]?.x1, words[next]?.x0];
  const start = left ?? (right ?? empty * EMPTY) - empty * EMPTY;
  const room = ((right ?? start + empty * EMPTY) - start) / empty;
  const at = start + (j - from - 1) * room;
  return { x0: at + room / 3, x1: at + (2 * room) / 3 };
}

const across = (ls: readonly Span[]): Span | null =>
  ls.length === 0 ? null : { x0: Math.min(...ls.map((l) => l.x0)), x1: Math.max(...ls.map((l) => l.x1)) };

/** Where the words of each column stand, and a column of none. */
export function placesOf(columns: readonly (readonly Span[])[]): Span[] {
  const words = columns.map(across);
  return words.map((w, j) => w ?? emptyAt(words, j));
}

/**
 * The widths in points of a table's columns, each its lines' words' left and right (`lines`), and its gutter: the
 * room a cell's margins make, both sides together. `ruled`: the columns between the rules the page draws down the
 * table, else null; `sides`: where the fills drawn over the table, and rules between some of its columns, start and
 * end across the page; `frame`: the sides of a frame drawn round it, else null.
 */
export function tableWidths(
  lines: readonly (readonly Span[])[],
  ruled: readonly Span[] | null,
  sides: readonly number[],
  frame: Span | null = null,
): { readonly widths: number[]; readonly gutter: number } {
  if (ruled !== null) {
    const room = ruled.flatMap((c, j) => {
      const words = across(lines[j] ?? []);
      return words === null ? [] : [words.x0 - c.x0, c.x1 - words.x1];
    });
    const margin = Math.max(0, Math.min(WORD_GUTTER / 2, ...room));
    const widths = ruled.map((c) => half(c.x1 - c.x0));
    return { widths, gutter: gutterOf(margin, widths, lines) };
  }
  const spans = placesOf(lines);
  const first = spans[0] as Span;
  const last = spans.at(-1) as Span;
  // The side drawn from `lo` to `hi` nearest `near`, or null: the table's left, between two columns, its right.
  const drawn = (lo: number, hi: number, near: number): number | null =>
    sides
      .filter((s) => s >= lo - 0.5 && s <= hi + 0.5)
      .sort((a, b) => Math.abs(a - near) - Math.abs(b - near))[0] ?? null;
  const between = spans.slice(1).map((s, j) => {
    const before = spans[j] as Span;
    return drawn(before.x1, s.x0, (before.x1 + s.x0) / 2);
  });
  const left = frame?.x0 ?? drawn(first.x0 - OUTER, first.x0, first.x0);
  const right = frame?.x1 ?? drawn(last.x1, last.x1 + OUTER, last.x1);
  const room = [
    ...(left === null ? [] : [first.x0 - left]),
    ...between.flatMap((s, j) => (s === null ? [] : [s - (spans[j] as Span).x1, (spans[j + 1] as Span).x0 - s])),
    ...(right === null ? [] : [right - last.x1]),
  ];
  const gaps = between.flatMap((s, j) => (s === null ? [((spans[j + 1] as Span).x0 - (spans[j] as Span).x1) / 2] : []));
  const margin = Math.max(0, Math.min(WORD_GUTTER / 2, ...room, ...gaps));
  const aligns = lines.map(alignOf);
  const edges = [
    left ?? first.x0 - margin,
    ...between.map((s, j) => {
      const [a, b] = [spans[j] as Span, spans[j + 1] as Span];
      if (s !== null) return s;
      const [rightSet, leftSet] = [aligns[j] === "right", aligns[j + 1] === "left"];
      if (rightSet && !leftSet) return a.x1 + margin;
      if (leftSet && !rightSet) return b.x0 - margin;
      return (a.x1 + b.x0) / 2;
    }),
    right ?? last.x1 + margin,
  ];
  const widths = edges.slice(1).map((e, j) => Math.max(1, half(e - (edges[j] ?? 0))));
  return { widths, gutter: gutterOf(margin, widths, lines) };
}
