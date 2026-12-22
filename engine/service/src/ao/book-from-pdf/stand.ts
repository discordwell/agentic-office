// How a table's columns stand on their page: left, right or centred, and how far in each label of a left column starts,
// by the steps its labels' left sides fall into, as an outline sets a group's rows under its name.
import type { CellAlign } from "../word-from-pdf/types.ts";
import { alignOf, cellAlign, type Span } from "../word-from-pdf/widths.ts";

export interface Stand {
  readonly align: CellAlign;
  readonly box: Span;
  /** Where the labels of a left column start, a place a step, the leftmost first. */
  readonly steps: readonly number[];
}

/** Points within which two labels start at one place. */
const ONE_PLACE = 2.5;
/** More places than an outline's steps are no steps. */
const MOST_STEPS = 6;

const middle = (s: Span): number => (s.x0 + s.x1) / 2;

/** Whether most cells have one middle, as centred ones do and labels of an outline do not. */
function centred(cells: readonly Span[]): boolean {
  const middles = cells.map(middle).sort((a, b) => a - b);
  const mid = middles[Math.floor(middles.length / 2)] ?? 0;
  return middles.filter((m) => Math.abs(m - mid) <= 1.5).length >= 0.6 * middles.length;
}

function stepsOf(cells: readonly Span[]): number[] {
  const steps: number[] = [];
  for (const x of cells.map((s) => s.x0).sort((a, b) => a - b)) if (x - (steps.at(-1) ?? -Infinity) > ONE_PLACE) steps.push(x);
  return steps.length > MOST_STEPS ? [] : steps;
}

/** How a column stands: words of one width line up at both sides, so its heading says which, then what it holds. */
export function standOf(cells: readonly Span[], heads: readonly Span[], figures: boolean): Stand {
  const box = { x0: Math.min(...cells.map((s) => s.x0)), x1: Math.max(...cells.map((s) => s.x1)) };
  const lined = (side: "x0" | "x1", all: readonly Span[]): boolean => all.every((s) => Math.abs(s[side] - box[side]) <= 1.5);
  if (cells.length === 0 || !lined("x0", cells) || !lined("x1", cells)) {
    const align = alignOf(cells);
    const really = align === "centre" && !centred(cells) ? "left" : align;
    return { align: really, box, steps: really === "left" ? stepsOf(cells) : [] };
  }
  const [left, right] = [lined("x0", heads), lined("x1", heads)];
  return { align: left === right ? (figures ? "right" : "left") : right ? "right" : "left", box, steps: [] };
}

/** How a cell of words stands in its column, and how many steps in. */
export function wordsStand(cell: Span, column: Stand): { readonly align: CellAlign; readonly steps: number } {
  const step = column.steps.findLastIndex((x) => cell.x0 >= x - 0.01);
  return step > 0 ? { align: "left", steps: step } : { align: cellAlign([cell], column.box, column.align), steps: 0 };
}
