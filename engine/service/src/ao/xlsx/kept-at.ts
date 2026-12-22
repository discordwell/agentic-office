// A line a save did not write is kept in the folder for the next save to take once fixed. The folder that save lays out
// numbers rows and columns as its inserts and deletes leave them, so a kept line takes the address its cell has there:
// kept as written, a line below an insert would name the cell the insert moved into its place. Its formulas move as
// the save's inserts and deletes move the cells they read, so no kept line holds a formula in numbers the file no
// longer has, which the next save would write as the agent's. So does a line of new rows or columns, a `+ |` line or an
// insert line; one that cannot be put in the folder's new numbers is not kept, and the receipt quotes it.
import { columnLetters } from "@agentic-office/types";
import { anchored, mapped, type Moving } from "./changed.ts";
import { shifted } from "./either-way.ts";
import { keptFormula, type Place } from "./new-formula.ts";
import type { Added, Keyed } from "./new-lines.ts";
import type { Insert } from "./parse.ts";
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

type Moved = (formula: string) => string | null;

/** A cell's text with its formula moved by `move`, the value after its arrow dropped once it moved; null with it. */
function cellMoved(text: string, move: Moved): string | null {
  const t = text.trim();
  if (!t.startsWith("=")) return text;
  const was = formulaPart(t).slice(1);
  const f = move(was);
  return f === null ? null : f === was ? text : ` =${f} `;
}

/** A line's text after its first `mark` with each formula moved, a line of bars cell by cell; null where one is. */
function formulasMoved(text: string, mark: "|" | ": ", move: Moved): string | null {
  const bar = text.indexOf(mark);
  if (bar < 0) return text;
  const rest = text.slice(bar + 1);
  const cells = (mark === "|" ? rest.split(/(?<!\\)\|/u) : [rest]).map((c) => cellMoved(c, move));
  return cells.includes(null) ? null : `${text.slice(0, bar + 1)}${cells.join("|")}`.trimEnd();
}

/**
 * Where the folder laid out anew has the rows and columns a line right under an insert line names: the lines that
 * insert adds by their place among them, every other where the save's `moves` leave it, nowhere at the number of one
 * the insert adds.
 */
function placeUnder(a: Added, moves: readonly Moving[]): Place {
  const first = anchored(a.after, a.axis, moves) + 1;
  return (n, axis) => {
    if (axis === a.axis && n > a.after && n <= a.after + a.count) return first + n - a.after - 1;
    const to = mapped(n, axis, moves);
    return axis === a.axis && to !== null && to >= first && to < first + a.count ? null : to;
  };
}

/**
 * The line with its address where the save's inserts and deletes on its sheet left what it names, a line under an
 * insert line by its place among the lines that insert adds; null when a delete took it. Its formulas move with it: one
 * of a line the folder shows as the file's own formulas do, a reference to a cell a delete took read `#REF!`.
 */
export function keptAt(
  given: string,
  p: Keyed,
  fill: Added | undefined,
  moves: readonly Moving[],
  sheet: string,
): string | null {
  const at: Place = fill === undefined ? (n, axis) => mapped(n, axis, moves) : placeUnder(fill, moves);
  const own = shifted(moves, sheet, "broken");
  const move: Moved = fill === undefined ? (f) => own(f) ?? f : (f) => keptFormula(f, sheet, at);
  const text = p.kind === "note" ? given : formulasMoved(given, p.kind === "row" ? "|" : ": ", move);
  return text === null ? null : addressed(text, p, at);
}

/** The line with the row or cells it names where `at` puts them; null where it puts one nowhere. */
export function addressed(text: string, p: Keyed, at: Place): string | null {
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
    ? text.replace(/^(\s+(?:note|link) on )[A-Za-z]{1,3}\d{1,7}/u, `$1${k}`)
    : text.replace(/^(\s*)[A-Za-z]{1,3}\d{1,7}/u, `$1${k}`);
}

/** A `+ |` line, and the text of one of its cells, with the formulas in the numbers `at` gives; null where one has none. */
export const newRowAt = (text: string, sheet: string, at: Place): string | null =>
  formulasMoved(text, "|", (f) => keptFormula(f, sheet, at));
export const newCellAt = (text: string, sheet: string, at: Place): string | null =>
  cellMoved(text, (f) => keptFormula(f, sheet, at))?.trim() ?? null;

/** An insert line with its place, and a new column's formula, where the save's `moves` leave them; null where one is gone. */
export function insertAt(text: string, o: Insert, moves: readonly Moving[], sheet: string): string | null {
  if (moves.length === 0) return text;
  const m = /^(\s*insert\b.*?\b(after|below|before|above) (?:(?:row|column) )?)([A-Za-z]{1,3}|\d+)\b(.*)$/iu.exec(text);
  const [, head = "", word = "", , rest = ""] = m ?? [];
  const to = anchored(o.after, o.axis, moves) + (/^(?:after|below)$/iu.test(word) ? 0 : 1);
  const formula = o.formula === null ? "" : formulaPart(o.formula).replace(/^=/u, "");
  const moved = formula === "" ? "" : keptFormula(formula, sheet, (n, axis) => mapped(n, axis, moves));
  if (m === null || to < 1 || moved === null) return null;
  const parts = rest.replace(/( · formula =?).*?(?= · |$)/u, (_, word: string) => `${word}${moved}`);
  return `${head}${o.axis === "rows" ? to : columnLetters(to)}${parts}`;
}
