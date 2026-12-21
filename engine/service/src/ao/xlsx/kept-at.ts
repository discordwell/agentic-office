// A line a save did not write is kept in the folder for the next save to take once fixed. The folder that save lays out
// numbers rows and columns as its inserts and deletes leave them, so a kept line takes the address its cell has there:
// kept as written, a line below an insert would name the cell the insert moved into its place. Its formulas move as
// the save's inserts and deletes move the cells they read, so no kept line holds a formula in numbers the file no
// longer has, which the next save would write as the agent's.
import { anchored, mapped, type Moving } from "./changed.ts";
import { shifted } from "./either-way.ts";
import type { Added, Keyed } from "./new-lines.ts";
import { cellKey } from "./sheet.ts";
import { formulaPart } from "./text.ts";

/**
 * The fact line under a kept line whose cells the saved file fills with another formula, `fresh` being the line the
 * layout gives them: that formula, so the values the folder shows under it are not read as the kept line's. A save
 * reads it as the layout's own (STILL_LINE); null when the cells hold no formula.
 */
export function stillLine(fresh: string): string | null {
  const m = /^([A-Z]+\d+(?::[A-Z]+\d+)?): (=.*)$/u.exec(fresh.trim());
  if (m === null) return null;
  const [, at = "", rest = ""] = m;
  const hold = at.includes(":") ? "hold" : "holds";
  return `# ${at} ${hold} ${formulaPart(rest)} still: the line above was not written`;
}
export const STILL_LINE: RegExp = /^# [A-Z]+\d+(?::[A-Z]+\d+)? holds? =.* still: the line above was not written$/u;

/** A cell's text with its formula moved by `move`, the value after its arrow dropped once it moved. */
function cellMoved(text: string, move: (f: string) => string | null): string {
  const t = text.trim();
  if (!t.startsWith("=")) return text;
  const was = formulaPart(t).slice(1);
  const f = move(was) ?? was;
  return f === was ? text : ` =${f} `;
}

/**
 * A kept line's formulas moved as the save's inserts and deletes on `sheet` move their cells, a reference to a cell a
 * delete took read `#REF!` as the file's own formulas read it; a formula it cannot read stays as written.
 */
function formulasMoved(text: string, p: Keyed, moves: readonly Moving[], sheet: string): string {
  if (p.kind === "note") return text;
  const move = shifted(moves, sheet, "broken");
  const bar = text.indexOf(p.kind === "row" ? "|" : ": ");
  if (bar < 0) return text;
  const rest = text.slice(bar + 1);
  const cells = p.kind === "row" ? rest.split(/(?<!\\)\|/u) : [rest];
  return `${text.slice(0, bar + 1)}${cells.map((c) => cellMoved(c, move)).join("|")}`.trimEnd();
}

/**
 * The line with its address where the save's inserts and deletes on its sheet left what it names, a line under an
 * insert line by its place among the lines that insert adds; null when a delete took it.
 */
export function keptAt(
  given: string,
  p: Keyed,
  fill: Added | undefined,
  moves: readonly Moving[],
  sheet: string,
): string | null {
  // A line under an insert line is in the numbers of the lines that insert adds already.
  const text = fill === undefined ? formulasMoved(given, p, moves, sheet) : given;
  const at = (n: number, axis: "rows" | "cols"): number | null => {
    if (fill?.axis !== axis) return mapped(n, axis, moves);
    return anchored(fill.after, axis, moves) + n - fill.after;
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
