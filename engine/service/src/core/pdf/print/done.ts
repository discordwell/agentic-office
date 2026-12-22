// A new line as it is printed: its rows of letters and the pieces that draw them, with what the next line goes by.
import type { Rect } from "@agentic-office/types";
import type { PlannedLetter } from "../words/planned.ts";
import type { Before } from "./before.ts";
import type { Printed } from "./lines.ts";
import type { Like } from "./pattern.ts";
import { boxOfRow, type PlacedRow } from "./place.ts";
import type { RowAt } from "./rows.ts";
import type { Piece } from "./set-like.ts";
import type { DrawnLine } from "./write.ts";

/** A line printed, with what one after it goes by. */
export interface Done extends Printed, Pick<Before, "side" | "step" | "role" | "own"> {
  /** The rows it is set like. */
  readonly like: Like | null;
  /** The row that says it already; null for a new line. */
  readonly there: RowAt | null;
}
/** A line set, before the page takes it. */
export type SetLine = Omit<Done, "line" | "down" | "by" | "goes">;

export const lineOf = (d: Done): RowAt | null => {
  const [top, last] = [d.rows[0], d.rows.at(-1)];
  if (top === undefined || last === undefined) return null;
  const rect = { x0: top.x, x1: top.x + top.width, top: top.base - d.size, bottom: last.base + 0.25 * d.size };
  return { block: -1, cells: [], first: top.base, last: last.base, rect, table: false };
};
/** How far apart the baselines of one row may be, in points, as a point's mark stands lower than its words. */
const ALONG = 3;
/** The rows some pieces make: those on one baseline as one, from the first's left to the last's right. */
export function rowsIn(pieces: readonly Piece[]): PlacedRow[] {
  const lines: PlacedRow[][] = [];
  for (const r of pieces.flatMap((x) => x.rows).sort((a, b) => a.base - b.base)) {
    const last = lines.at(-1);
    if (last?.[0] !== undefined && r.base - last[0].base < ALONG) last.push(r);
    else lines.push([r]);
  }
  return lines.map((rs) => {
    const x = Math.min(...rs.map((r) => r.x));
    const widest = rs.reduce((a, b) => (b.width > a.width ? b : a));
    return { runs: rs.flatMap((r) => r.runs), x, base: widest.base, width: Math.max(...rs.map((r) => r.x + r.width)) - x };
  });
}

/** The boxes new lines stand in, and their letters as the page is to show them. */
export const boxesOfLine = (d: DrawnLine): Rect[] => d.rows.map((r) => boxOfRow(r, d.size));
export function lettersOfLine(d: DrawnLine): PlannedLetter[] {
  return d.rows.flatMap((r) => {
    let x = r.x;
    return r.runs.flatMap((run) =>
      run.letters.flatMap((l) => {
        const at = x;
        x += l.w * d.size;
        return l.ch === " " ? [] : [{ ch: l.ch, size: d.size, x: at, y: r.base }];
      }),
    );
  });
}
