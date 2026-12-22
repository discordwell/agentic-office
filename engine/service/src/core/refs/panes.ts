// The frozen panes of a sheet beside lines put in or taken out. A header stays in view: rows put in above or among the
// frozen rows are frozen with them, as a title over a header, and those taken out of them are frozen no more. What
// scrolls starts right under the frozen rows, where it did, so a line put in there shows as the file opens; one that
// was scrolled down goes on showing the lines it showed. Columns alike.
import type { LineChange } from "../formula/index.ts";
import { deletedSpan, keptLine } from "./span.ts";

/** Along an axis: how many lines are frozen, and the first that shows under them. */
export interface Frozen {
  readonly lines: number;
  readonly next: number;
}

/** Standing panes grow to so many lines: more would leave too little to scroll. */
const MOST = 10;

/** `most`: the lines frozen past which lines put in among them leave the panes as they stand. */
export function frozenAfter({ lines, next }: Frozen, c: LineChange, most: number = MOST): Frozen {
  const now = c.delta <= 0 ? without(lines, c) : c.at <= lines && lines + c.delta <= most ? lines + c.delta : lines;
  return { lines: now, next: next === lines + 1 ? now + 1 : Math.max(keptLine(next, c), now + 1) };
}

/** Panes whose every line is taken out keep their number: the lines that come up are frozen in their place. */
function without(lines: number, c: LineChange): number {
  const [first, last] = deletedSpan(c);
  const left = lines - Math.max(0, Math.min(last, lines) - first + 1);
  return left === 0 ? lines : left;
}

/** A sheet's frozen rows and columns after its line changes, in their order. */
export function panesAfter(
  f: { readonly rows: number; readonly cols: number } | null,
  changes: readonly LineChange[],
): { readonly rows: number; readonly cols: number } | null {
  if (f === null) return null;
  const along = (axis: LineChange["axis"], n: number): number =>
    changes.reduce((lines, c) => (c.axis === axis ? frozenAfter({ lines, next: lines + 1 }, c).lines : lines), n);
  return { rows: along("row", f.rows), cols: along("col", f.cols) };
}
