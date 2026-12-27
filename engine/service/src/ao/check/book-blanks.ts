// Cells left empty in a row that a change put into a list, where every row round it holds one: a price nobody typed, a
// formula that was not copied down.
import { shownFormula, translateFormula } from "../../core/formula/index.ts";
import type { CellModel, FormulaRef, SheetModel } from "../../core/sml/index.ts";
import { valueOf } from "./book-recast.ts";
import type { RowMap } from "./book-rows.ts";
import { cellKey } from "../xlsx/sheet.ts";
import { cut, listed, type Finding } from "./things.ts";
import { WAITS } from "./written-over.ts";

/** Rows of the list looked at on each side of a new one, and the least that tell what a row of it holds. */
const [ROUND, LEAST] = [6, 4];
/** Fewer cells than this make no row of a list. */
const HELD = 2;
/** A balance taken over from before the list, or on to the next: nobody it was paid to, and no kind of its own. */
const CARRIED = /\b(?:opening|starting|closing) balance\b|\b(?:brought|carried) (?:forward|down|over)\b|\b[bc]\/[fd]\b/iu;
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

export function blankFindings(s: SheetModel, sheets: readonly SheetModel[], rows: RowMap, sortOf: (c: CellModel) => Sort): Finding[] {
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
    if (cols.length === 0 || cols.length * 2 > every.length) return [];
    const [waiting, vain] = [cols.filter((c) => looksUpNothing(s, r, c, beside)), cols.filter((c) => looksInVain(s, sheets, r, c, beside))];
    const told = cols.filter((c) => !waiting.includes(c) && !waitsOn(s, r, c, beside, [...waiting, ...vain]));
    return [{ r, cols: told, reckoned: new Map(told.filter((c) => !vain.includes(c)).flatMap((c) => { const f = theirs(s, r, c, over, under); return f === null ? [] : [[c, f] as const]; })), texts: s.cells.row(r).flatMap((c) => (c.input.kind === "text" ? [c.input.s] : [])) }];
  });
  // What the rows round it reckon is theirs to copy; the rest somebody has to know.
  return [
    ...emptyIn(s, blank.map((b) => ({ ...b, cols: b.cols.filter((c) => b.reckoned.get(c) !== undefined) })), blank.flatMap((b) => [...b.reckoned.values()]).toSorted((a, b) => Number(a === "") - Number(b === ""))[0]),
    ...emptyIn(s, blank.filter((b) => !b.texts.some((t) => CARRIED.test(t))).map((b) => ({ ...b, cols: b.cols.filter((c) => b.reckoned.get(c) === undefined) }))),
  ];
}

const LOOKUPS: ReadonlySet<string> = new Set(["VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "MATCH", "XMATCH"]);
const CAUGHT: ReadonlySet<string> = new Set(["IFERROR", "IFNA", "IF"]);
/** The lookup that the rows beside have in a column, and the columns of its own row that it reads; null where they have none, or one that says itself what to show where nothing is found. */
function lookupIn(s: SheetModel, c: number, beside: readonly number[]): { readonly stored: string; readonly refs: readonly FormulaRef[]; readonly own: readonly number[] } | null {
  const near = beside.flatMap((b) => s.cells.get(b, c) ?? []).find((x) => x.formula !== null);
  const formula = near?.formula;
  if (near === undefined || formula == null || !formula.functions.some((f) => LOOKUPS.has(f)) || formula.functions.some((f) => CAUGHT.has(f))) return null;
  return { stored: formula.stored, refs: formula.refs, own: formula.refs.flatMap((ref) => (ref.kind === "cell" && ref.sheet === null && !ref.absolute[0] && ref.range.top === near.at.row ? [ref.range.left] : [])) };
}

/** Whether the formula the rows beside have looks up a cell of its row that this row has nothing in yet: it would give #N/A, and the empty cell is told of itself. */
const looksUpNothing = (s: SheetModel, r: number, c: number, beside: readonly number[]): boolean =>
  lookupIn(s, c, beside)?.own.some((col) => {
    const read = s.cells.get(r, col);
    return !holds(s, r, col) || (read?.input.kind === "text" && WAITS.test(read.input.s.trim()));
  }) === true;

/** Whether it looks up words of this row that stand nowhere in the lists it reads, "New" for a code: it would give #N/A too, and somebody has to know what belongs there. */
function looksInVain(s: SheetModel, sheets: readonly SheetModel[], r: number, c: number, beside: readonly number[]): boolean {
  const lookup = lookupIn(s, c, beside);
  const keys = (lookup?.own ?? []).flatMap((col) => s.cells.get(r, col) ?? []).filter((x) => x.input.kind === "text").map(valueOf);
  const lists = lookup?.refs.filter((ref) => ref.kind !== "cell") ?? [];
  // Words put together from several cells stand in none of them.
  if (keys.length === 0 || lists.length === 0 || lookup?.stored.includes("&") === true) return false;
  const held = lists.map((ref) => cellsOf(ref, s, sheets));
  // A list by its name, or one whose formulas nobody worked out yet, may hold the words.
  if (held.some((cells) => cells === null || cells.some((x) => x.formula !== null && x.cached === null))) return false;
  const values = new Set(held.flatMap((cells) => (cells ?? []).map(valueOf)));
  return keys.some((k) => !values.has(k));
}

/** The cells of a range; null where the formula does not say itself which they are. */
function cellsOf(ref: FormulaRef, s: SheetModel, sheets: readonly SheetModel[]): CellModel[] | null {
  if (ref.kind !== "range" && ref.kind !== "whole_cols") return null;
  const on = ref.sheet === null ? s : sheets.find((x) => x.key === ref.sheet);
  if (on === undefined) return null;
  const { left, right, top, bottom } = "range" in ref ? ref.range : { left: ref.first, right: ref.last, top: 1, bottom: Infinity };
  const rows = on.cells.rowNumbers().filter((r) => r >= top && r <= bottom);
  return rows.flatMap((r) => on.cells.row(r).filter((x) => x.at.col >= left && x.at.col <= right));
}

/** Whether the formula the rows beside have reads a cell of its row that is left empty for having nothing to look up yet: a cost of a price that is not there. */
function waitsOn(s: SheetModel, r: number, c: number, beside: readonly number[], unread: readonly number[]): boolean {
  const near = beside.flatMap((b) => s.cells.get(b, c) ?? []).find((x) => x.formula !== null);
  return near?.formula?.refs.some((ref) => ref.kind === "cell" && ref.sheet === null && !ref.absolute[0] && ref.range.top === near.at.row && unread.includes(ref.range.left)) === true;
}

/** Where every row beside a new one but the list's heading has a formula, the one its own cell would have, `E4 =C4*D4`, "" where they differ; null where one of them holds something else. */
function theirs(s: SheetModel, r: number, c: number, over: readonly number[], under: readonly number[]): string | null {
  const [every, below] = [over.map((b) => s.cells.get(b, c)), under.map((b) => s.cells.get(b, c))];
  const above = every.slice(0, every.findLastIndex((x) => x?.formula != null) + 1);
  const headed = every.slice(above.length).every((x) => x?.input.kind === "text");
  const all = [...above, ...below];
  if (!headed || all.length === 0 || all.some((x) => x?.formula == null)) return null;
  // Rows a script moved down without their formulas read the row above their own: those over the new one stand where they stood.
  const [one] = [all, above].flatMap((cells) => (cells.length > 1 && new Set(cells.map((x) => x?.formula?.relative)).size === 1 ? cells.slice(0, 1) : []));
  const own = one?.formula?.parsed === true ? translateFormula(one.formula.stored, one.at, { row: r, col: c }) : null;
  return own === null ? "" : `${cellKey(r, c)} \`=${cut(shownFormula(own.text), 80)}\``;
}

interface Blank {
  readonly r: number;
  readonly cols: readonly number[];
  readonly texts: readonly string[];
}
/** `formula`: one of those the rows round them have there, by which the cells are reckoned; undefined where they hold words or figures. */
function emptyIn(s: SheetModel, every: readonly Blank[], formula?: string): Finding[] {
  const blank = every.filter((b) => b.cols.length > 0);
  if (blank.length === 0) return [];
  const cells = blank.flatMap(({ r, cols }) => cols.map((c) => cellKey(r, c)));
  const more = blank.length - NAMED;
  const each = blank.slice(0, NAMED).map(({ r, cols, texts: [words = ""] }) => `${listed(cols.map((c) => cellKey(r, c)))}${words === "" ? "" : ` ("${cut(words, 32)}")`}`);
  const [one, it] = [cells.length === 1, cells.length === 1 ? "it" : "them"];
  return [{
    key: `blank ${s.name} ${cells.join(" ")}`,
    at: `sheet "${s.name}", ${each.join("; ")}${more > 0 ? ` and ${more} more new rows` : ""}`,
    seen: `${one ? "empty in a new row" : `empty in ${blank.length === 1 ? "a new row" : "new rows"}`}, where every row round ${blank.length === 1 ? "it" : "them"} ${formula === undefined ? "holds something" : "has a formula"}`,
    fix: formula === undefined ? `Fill ${it} in only where the request or the file gives the words; else leave ${it} empty and name ${it} in your reply. Never make one up` : `Give ${it} the formula${one ? "" : "s"} of the rows round ${blank.length === 1 ? "it" : "them"}${formula === "" ? "" : `, ${formula}${one ? "" : " and so on"}`}`,
    rank: 2,
    rows: blank.map((b) => b.texts),
  }];
}
