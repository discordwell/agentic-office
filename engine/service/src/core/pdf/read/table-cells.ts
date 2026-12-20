// A table block's lines as rows of cells. Lines whose tops sit within a third of a line of each other are one row,
// left to right. A line alone in its row that starts inside a cell of the row above and sits under that cell's last
// line closer than half a line is that cell's next line, as a label that wraps inside its row's box.
import type { TextLine } from "./model.ts";

/** How far left of a cell's start, in points, its wrapped line may start (inferred from typeset tables). */
const ALIGN = 2.5;
/** The most gap, in line heights, between a cell's line and its wrapped next one; rows sit further apart. */
const WRAP = 0.5;

/** The rows of `lines`, indexes into `all`, each row its cells left to right, each cell its lines top down. */
export function tableCells(all: readonly TextLine[], lines: readonly number[]): number[][][] {
  const rect = (k: number): TextLine["rect"] | undefined => all[k]?.rect;
  const rows: number[][] = [];
  for (const k of [...lines].sort((a, b) => (rect(a)?.top ?? 0) - (rect(b)?.top ?? 0))) {
    const row = rows.at(-1);
    const first = rect(row?.[0] ?? -1);
    const r = rect(k);
    const tol = first === undefined ? 0 : (first.bottom - first.top) / 3;
    if (row !== undefined && first !== undefined && r !== undefined && Math.abs(r.top - first.top) <= tol)
      row.push(k);
    else rows.push([k]);
  }
  const out: number[][][] = [];
  for (const row of rows) {
    const cells = [...row].sort((a, b) => (rect(a)?.x0 ?? 0) - (rect(b)?.x0 ?? 0)).map((k) => [k]);
    const [only] = row;
    const r = rect(only ?? -1);
    const above = out.at(-1);
    const starts = (above ?? []).map((c) => rect(c[0] ?? -1)?.x0 ?? 0);
    const into = (above ?? []).findIndex((c, i) => {
      const last = rect(c.at(-1) ?? -1);
      const next = starts[i + 1] ?? Number.POSITIVE_INFINITY;
      if (r === undefined || last === undefined) return false;
      const h = r.bottom - r.top;
      return r.x0 >= (starts[i] ?? 0) - ALIGN && r.x0 < next && r.top - last.bottom < WRAP * h;
    });
    const cell = above?.[into];
    if (row.length === 1 && only !== undefined && cell !== undefined) cell.push(only);
    else out.push(cells);
  }
  return out;
}
