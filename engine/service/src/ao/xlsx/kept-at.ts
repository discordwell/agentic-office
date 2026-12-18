// A line a save did not write is kept in the folder for the next save to take once fixed. The folder that save lays out
// numbers rows and columns as its inserts and deletes leave them, so a kept line takes the address its cell has there:
// kept as written, a line below an insert would name the cell the insert moved into its place.
import { mapped, type Moving } from "./changed.ts";
import type { Added, Keyed } from "./new-lines.ts";
import { cellKey } from "./sheet.ts";

/**
 * The line with its address where the save's inserts and deletes on its sheet left what it names, a line under an
 * insert line by its place among the lines that insert adds; null when a delete took it.
 */
export function keptAt(
  text: string,
  p: Keyed,
  fill: Added | undefined,
  moves: readonly Moving[],
): string | null {
  const at = (n: number, axis: "rows" | "cols"): number | null => {
    if (fill?.axis !== axis) return mapped(n, axis, moves);
    const to = mapped(fill.after, axis, moves);
    return to === null ? null : to + n - fill.after;
  };
  const cell = (row: number, col: number): string | null => {
    const [r, c] = [at(row, "rows"), at(col, "cols")];
    return r === null || c === null ? null : cellKey(r, c);
  };
  if (p.kind === "row") {
    const r = at(p.row, "rows");
    return r === null ? null : text.replace(/^(\s*)\d+/u, `$1${r}`);
  }
  if (p.kind === "range") {
    const [a, z] = [cell(p.area.top, p.area.left), cell(p.area.bottom, p.area.right)];
    return a === null || z === null
      ? null
      : text.replace(/^(\s*)[A-Za-z]{1,3}\d{1,7}:[A-Za-z]{1,3}\d{1,7}/u, `$1${a}:${z}`);
  }
  const k = cell(p.row, p.col);
  if (k === null) return null;
  return p.kind === "note"
    ? text.replace(/^(\s+note on )[A-Za-z]{1,3}\d{1,7}/u, `$1${k}`)
    : text.replace(/^(\s*)[A-Za-z]{1,3}\d{1,7}/u, `$1${k}`);
}
