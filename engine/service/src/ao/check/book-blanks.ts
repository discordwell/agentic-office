// Cells left empty in a row that a change put into a list, where every row round it holds one: a price nobody typed, a
// formula that was not copied down.
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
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

/** For each row of `rows`, which are gone through in that order, the last rows before it that the old sheet had, the nearest first, back to an empty one. */
function passed(rows: readonly number[], step: 1 | -1, isRow: (r: number) => boolean, old: ReadonlySet<number>): Map<number, readonly number[]> {
  const out = new Map<number, readonly number[]>();
  let run: readonly number[] = [];
  let last = rows[0] ?? 0;
  for (const r of rows) {
    if (r !== last && r !== last + step) run = [];
    out.set(r, run);
    if (!isRow(r)) run = [];
    else if (old.has(r)) run = [r, ...run].slice(0, ROUND);
    last = r;
  }
  return out;
}

/** Whether a row counts or sums up those round it instead of being one of them: a formula of its own where they hold another, or none. */
const another = (s: SheetModel, r: number, beside: readonly number[]): boolean =>
  s.cells.row(r).some(({ at, formula }) => {
    const theirs = beside.flatMap((b) => s.cells.get(b, at.col) ?? []);
    return formula !== null && theirs.length > 0 && !theirs.some((c) => c.formula?.relative === formula.relative);
  });

/** A list this wide holds more in a row than a name and one figure. */
const WIDE = 4;
type Sort = "text" | "number" | "date";
/** Whether a new row above or below a list is a label with its one value, as "Today" and the day, and no row of the list. */
function isLabel(s: SheetModel, r: number, own: readonly number[], every: readonly number[], beside: readonly number[], sortOf: (c: CellModel) => Sort): boolean {
  const [label, value] = own.map((c) => s.cells.get(r, c));
  if (own.length !== 2 || label === undefined || value === undefined || value.at.col !== label.at.col + 1 || sortOf(label) !== "text") return false;
  const theirs = beside.flatMap((b) => s.cells.get(b, value.at.col) ?? []);
  if (theirs.filter((c) => sortOf(c) === sortOf(value)).length * 2 < theirs.length) return true;
  // One like it beside it makes the two rows of the list that somebody has yet to fill in.
  return every.length >= WIDE && ![r - 1, r + 1].some((n) => !beside.includes(n) && colsIn(s, n).length === 2);
}

/** The columns of the list that a row has a part in: those of a table that stands beside it on the same rows are not its own. */
function ownBlock(every: readonly number[], own: readonly number[]): number[] {
  const blocks: number[][] = [];
  for (const c of every) {
    const last = blocks.at(-1);
    if (last !== undefined && last.at(-1) === c - 1) last.push(c);
    else blocks.push([c]);
  }
  return blocks.filter((b) => b.some((c) => own.includes(c))).flat();
}

export function blankFindings(s: SheetModel, rows: RowMap, sortOf: (c: CellModel) => Sort): Finding[] {
  const old = new Set([...rows.now.values(), ...rows.sorted.keys()]);
  const all = s.cells.rowNumbers();
  const isRow = (r: number): boolean => colsIn(s, r).length >= HELD;
  const anew = all.filter((r) => !old.has(r) && isRow(r));
  if (anew.length === 0) return [];
  const [above, below] = [passed(all, 1, isRow, old), passed(all.toReversed(), -1, isRow, old)];
  // A cell with a note says itself what is open.
  const noted = new Set(s.notes.map((n) => cellKey(n.at.row, n.at.col)));
  const merged = (r: number, c: number): boolean => s.merges.some((m) => r >= m.top && r <= m.bottom && c >= m.left && c <= m.right);
  const blank = anew.flatMap((r) => {
    const own = colsIn(s, r);
    const [over, under] = [above.get(r) ?? [], below.get(r) ?? []];
    const beside = [...over, ...under];
    if (beside.length < LEAST) return [];
    if (another(s, r, beside)) return [];
    const every = ownBlock(colsIn(s, beside[0] ?? r).filter((c) => beside.every((b) => holds(s, b, c))), own);
    if ((over.length === 0 || under.length === 0) && isLabel(s, r, own, every, beside, sortOf)) return [];
    // What stands in the column next to it, which the others leave empty, is this row's: a credit among debits.
    const instead = (c: number): boolean => [c - 1, c + 1].some((d) => own.includes(d) && beside.filter((b) => holds(s, b, d)).length * 2 < beside.length);
    const cols = every.filter((c) => !own.includes(c) && !merged(r, c) && !noted.has(cellKey(r, c)) && !instead(c));
    // A row that shares less than half of what the others hold is a heading or a note between them.
    return cols.length === 0 || cols.length * 2 > every.length ? [] : [{ r, cols, texts: s.cells.row(r).flatMap((c) => (c.input.kind === "text" ? [c.input.s] : [])) }];
  });
  if (blank.length === 0) return [];
  const cells = blank.flatMap(({ r, cols }) => cols.map((c) => cellKey(r, c)));
  const more = blank.length - NAMED;
  const each = blank.slice(0, NAMED).map(({ r, cols, texts: [words = ""] }) => `${listed(cols.map((c) => cellKey(r, c)))}${words === "" ? "" : ` ("${cut(words, 32)}")`}`);
  const [one, it] = [cells.length === 1, cells.length === 1 ? "it" : "them"];
  return [{
    key: `blank ${s.name} ${cells.join(" ")}`,
    at: `sheet "${s.name}", ${each.join("; ")}${more > 0 ? ` and ${more} more new rows` : ""}`,
    seen: `${one ? "empty in a new row" : `empty in ${blank.length === 1 ? "a new row" : "new rows"}`}, where every row round ${blank.length === 1 ? "it" : "them"} holds something`,
    fix: `Fill ${it} in only where the request or the file gives the words; else leave ${it} empty and name ${it} in your reply. Never make one up`,
    rank: 2,
    rows: blank.map((b) => b.texts),
  }];
}
