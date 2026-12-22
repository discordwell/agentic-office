// Cells left empty in a row that a change put into a list, where every row round it holds one: a price nobody typed, a
// formula that was not copied down.
import type { SheetModel } from "../../core/sml/index.ts";
import type { RowMap } from "./book-rows.ts";
import { cellKey } from "../xlsx/sheet.ts";
import { cut, listed, type Finding } from "./things.ts";

/** Rows of the list looked at on each side of a new one, and the least that tell what a row of it holds. */
const [ROUND, LEAST] = [6, 4];
/** Fewer cells than this make no row of a list. */
const HELD = 2;
/** Rows told one by one. */
const NAMED = 4;

const holds = (s: SheetModel, r: number, c: number): boolean => {
  const cell = s.cells.get(r, c);
  return cell !== undefined && (cell.formula !== null || cell.input.kind !== "empty");
};
const colsIn = (s: SheetModel, r: number): number[] => s.cells.row(r).flatMap((c) => (holds(s, r, c.at.col) ? [c.at.col] : []));

/** The rows of the list next to `r` that the old sheet had, each way until an empty one. */
function round(s: SheetModel, r: number, old: ReadonlySet<number>): number[] {
  const side = (step: number): number[] => {
    const out: number[] = [];
    for (let at = r + step; out.length < ROUND && colsIn(s, at).length >= HELD; at += step) if (old.has(at)) out.push(at);
    return out;
  };
  return [...side(-1), ...side(1)];
}

export function blankFindings(s: SheetModel, rows: RowMap): Finding[] {
  const old = new Set(rows.now.values());
  const merged = (r: number, c: number): boolean => s.merges.some((m) => r >= m.top && r <= m.bottom && c >= m.left && c <= m.right);
  const blank = s.cells.rowNumbers().flatMap((r) => {
    const own = colsIn(s, r);
    if (old.has(r) || own.length < HELD) return [];
    const beside = round(s, r, old);
    if (beside.length < LEAST) return [];
    const every = colsIn(s, beside[0] ?? r).filter((c) => beside.every((b) => holds(s, b, c)));
    const cols = every.filter((c) => !own.includes(c) && !merged(r, c));
    // A row that shares less than half of what the others hold is a heading or a note between them.
    return cols.length === 0 || cols.length * 2 > every.length ? [] : [{ r, cols, words: s.cells.row(r).flatMap((c) => (c.input.kind === "text" ? [c.input.s] : []))[0] ?? "" }];
  });
  if (blank.length === 0) return [];
  const cells = blank.flatMap(({ r, cols }) => cols.map((c) => cellKey(r, c)));
  const more = blank.length - NAMED;
  const each = blank.slice(0, NAMED).map(({ r, cols, words }) => `${listed(cols.map((c) => cellKey(r, c)))}${words === "" ? "" : ` ("${cut(words, 32)}")`}`);
  const one = cells.length === 1;
  return [{
    key: `blank ${s.name} ${cells.join(" ")}`,
    at: `sheet "${s.name}", ${each.join("; ")}${more > 0 ? ` and ${more} more new rows` : ""}`,
    seen: `${one ? "empty in a new row" : `empty in ${blank.length === 1 ? "a new row" : "new rows"}`}, where every row round ${blank.length === 1 ? "it" : "them"} holds something`,
    fix: `Fill ${one ? "it" : "them"} in as the others are, or say in your reply what is still open`,
    rank: 2,
  }];
}
