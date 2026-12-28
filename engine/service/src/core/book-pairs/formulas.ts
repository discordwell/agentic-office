// Whether a formula is the one it was, wherever its rows, columns and sheets went and whichever program spelled it. A
// reference is the same where it reads the cells it read, now where they stand, or the cells at the places it read, as
// Excel leaves one into a list that was sorted; and a formula is the same that reads as far from its own cell as before.
import type { SheetKey } from "@agentic-office/types";
import { functionName, tokenizeFormula, type Corner, type Prefix, type SheetNames, type Target, type Token, type Tokens } from "../formula/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { numberSign } from "./signs.ts";
import type { AxisMap, SheetMap } from "./sheet-map.ts";
import { inverseMap, rowsOf, UNMOVED_SHEET } from "./sheet-map.ts";

/** What of two workbooks the reading of a formula hangs on. */
export interface BookMaps {
  readonly old: WorkbookModel;
  readonly now: WorkbookModel;
  /** Each older sheet, by its key, with the newer one it is and where its lines went. */
  readonly sheets: ReadonlyMap<SheetKey, { readonly now: SheetModel; readonly map: SheetMap }>;
}

export const namesOf = (m: WorkbookModel): SheetNames => {
  const by = new Map(m.sheets.map((s) => [s.name.toLowerCase(), s.key]));
  return { key: (name) => by.get(name.toLowerCase()) ?? null };
};

/** One token as it is held against another: its kind and what it says, a reference by where it leads. */
type Atom =
  | { readonly kind: "word"; readonly says: string }
  | { readonly kind: "ref"; readonly book: string; readonly sheets: readonly (SheetKey | string)[]; readonly target: Target };

/** The functions whose last argument is a yes or no, which a program writes as 1 or as TRUE. */
const YES_OR_NO: ReadonlyMap<string, number> = new Map([
  ["VLOOKUP", 4], ["HLOOKUP", 4], ["NORMDIST", 4], ["NORM.DIST", 4], ["NORM.S.DIST", 2], ["POISSON", 3], ["POISSON.DIST", 3],
  ["BINOMDIST", 4], ["BINOM.DIST", 4], ["WEIBULL", 4], ["WEIBULL.DIST", 4], ["EXPONDIST", 3], ["EXPON.DIST", 3], ["GAMMADIST", 4],
  ["GAMMA.DIST", 4], ["DAYS360", 3], ["LINEST", 3], ["LOGEST", 3], ["TREND", 4], ["GROWTH", 4], ["ADDRESS", 4], ["INDIRECT", 2],
]);

function atomsOf(tokens: Tokens, host: SheetKey, names: SheetNames): Atom[] {
  const out: Atom[] = [];
  const list = tokens.list.filter((t) => t.kind !== "space");
  const raw = (t: Token): string => tokens.text.slice(t.start, t.end);
  const open: { name: string; arg: number }[] = [];
  let braces = 0;
  for (let k = 0; k < list.length; k++) {
    const t = list[k];
    if (t === undefined) break;
    const word = (says: string): void => void out.push({ kind: "word", says });
    switch (t.kind) {
      case "func": {
        const name = functionName(t.name);
        if ((name === "TRUE" || name === "FALSE") && list[k + 1]?.kind === "open" && list[k + 2]?.kind === "close") {
          word(name);
          k += 2;
        } else word(`${name}(`);
        break;
      }
      case "open": {
        const before = list[k - 1];
        open.push({ name: before?.kind === "func" ? functionName(before.name) : "", arg: 1 });
        if (before?.kind !== "func") word("(");
        break;
      }
      case "close":
        open.pop();
        word(")");
        break;
      case "comma":
      case "semicolon": {
        const call = open.at(-1);
        if (braces === 0 && call !== undefined) call.arg++;
        word(braces === 0 ? "," : raw(t));
        break;
      }
      case "brace_open":
      case "brace_close":
        braces += t.kind === "brace_open" ? 1 : -1;
        word(raw(t));
        break;
      case "number":
        word(numberSign(Number(raw(t))));
        break;
      case "bool":
        word(raw(t).toUpperCase());
        break;
      case "ref":
        out.push({ kind: "ref", ...ledTo(t.prefix, host, names), target: t.target });
        break;
      default:
        word(raw(t));
    }
    const [call, last] = [open.at(-1), out.at(-1)];
    const next = list[k + 1]?.kind;
    const alone = next === "close" || next === "comma" || next === "semicolon";
    if (alone && call !== undefined && YES_OR_NO.get(call.name) === call.arg && last?.kind === "word" && out.length > 1) {
      if (last.says === "1") out[out.length - 1] = { kind: "word", says: "TRUE" };
      if (last.says === "0") out[out.length - 1] = { kind: "word", says: "FALSE" };
    }
  }
  return out;
}

function ledTo(p: Prefix | null, host: SheetKey, names: SheetNames): { book: string; sheets: (SheetKey | string)[] } {
  if (p === null) return { book: "", sheets: [host] };
  // [0] is the workbook itself.
  if (p.book !== null && p.book !== "[0]") return { book: p.book, sheets: [p.first ?? "", p.last ?? ""] };
  const of = (name: string | null): (SheetKey | string)[] => (name === null ? [] : [names.key(name) ?? name.toLowerCase()]);
  return { book: "", sheets: p.first === null ? [host] : [...of(p.first), ...of(p.last)] };
}

/** The lines `a` to `b` of the older sheet as an area is written, where they stand now: from the first that is left to the last. */
export function linesNow(map: AxisMap, a: number, b: number): readonly [number, number] | null {
  let [p, q] = [a, b];
  while (p <= q && map.place(p) === null) p++;
  while (q >= p && map.place(q) === null) q--;
  const [x, y] = [map.place(p), map.place(q)];
  return p > q || x === null || y === null ? null : [x, y];
}

/**
 * How a reference to one line of a list that was sorted leads on: with the line, or to what stands in its place. "ends": an
 * area may have lost lines at one end and got some at the other, those that are gone or new there.
 */
type Way = "cells" | "places" | "ends";

/** Whether an area's lines are those the older one read: one more or fewer at an end is a change of the area. */
function sameLines(map: AxisMap, way: Way, max: number, a: readonly [Corner, Corner], b: readonly [Corner, Corner]): boolean {
  const [lo, hi] = [Math.min(a[0].n, a[1].n), Math.max(a[0].n, a[1].n)];
  const [x, y] = [Math.min(b[0].n, b[1].n), Math.max(b[0].n, b[1].n)];
  if (a[0].abs !== b[0].abs || a[1].abs !== b[1].abs) return false;
  if (map.same && lo === x && hi === y) return true;
  if (lo === hi) return x === y && (way === "cells" ? map.to(lo) : map.place(lo)) === x;
  if (lo === 1 && hi === max) return x === 1 && y === max;
  // One that was written on a blank line is new there too, and one that was emptied is gone.
  const ways = (m: AxisMap, first: number, last: number) => [linesNow(m, first, last), linesNow(m, ...filledEnds(m, first, last))];
  const is = ways(map, lo, hi);
  // A script that puts rows in may leave the text as it was: what it reads more or less at an end is blank then.
  const isText = lo === x && hi === y;
  const isAt = (m: AxisMap, end: 0 | 1, a: number, b: number): boolean => a === b || (isText && isBlankTo(m, end, a, b));
  if (way !== "ends") return is.some((w) => w !== null && isAt(map, 0, w[0], x) && isAt(map, 1, w[1], y));
  const back = map.inverse();
  const was = ways(back, x, y);
  // The last line both have may be the same though the list lost some there and got others.
  const meets = (end: 0 | 1, now: number, old: number): boolean =>
    is.some((w) => w !== null && isAt(map, end, w[end], now)) || was.some((w) => w !== null && isAt(back, end, w[end], old)) || is.some((w) => w !== null && was.some((v) => v !== null && map.place(v[end]) === w[end]));
  return meets(0, x, lo) && meets(1, y, hi);
}

/** So many blank lines are looked at. */
const MOST_BLANK = 5_000;
/** Whether the lines of the newer sheet by which areas that end at `a` and at `b` differ are blank there, and were in the older one. */
function isBlankTo(map: AxisMap, end: 0 | 1, a: number, b: number): boolean {
  const other = map.inverse();
  const [first, last] = [Math.min(a, b) + end, Math.max(a, b) + end - 1];
  if (last - first > MOST_BLANK) return false;
  for (let n = first; n <= last; n++) {
    const was = map.from(n);
    if (!other.isBlank(n) || (was !== null && !map.isBlank(was))) return false;
  }
  return true;
}

/** The lines without those at the ends that hold something here and stand blank there. */
function filledEnds(map: AxisMap, first: number, last: number): readonly [number, number] {
  const other = map.inverse();
  const isEmptied = (n: number): boolean => { const to = map.to(n); return to !== null && !map.isBlank(n) && other.isBlank(to); };
  let [p, q] = [first, last];
  while (p < q && isEmptied(p)) p++;
  while (q > p && isEmptied(q)) q--;
  return [p, q];
}

function sameTarget(map: SheetMap, way: Way, a: Target, b: Target): boolean {
  const [x, y] = [wholeOf(a), wholeOf(b)];
  if (x.kind === "area" && y.kind === "area")
    return sameLines(rowsOf(map, Math.min(x.a.col.n, x.b.col.n), Math.max(x.a.col.n, x.b.col.n)), way, MAX_ROWS, [x.a.row, x.b.row], [y.a.row, y.b.row]) && sameLines(map.cols, way, MAX_COLS, [x.a.col, x.b.col], [y.a.col, y.b.col]);
  if (x.kind === "rows" && y.kind === "rows") return sameLines(map.rows, way, MAX_ROWS, [x.a, x.b], [y.a, y.b]);
  if (x.kind === "cols" && y.kind === "cols") return sameLines(map.cols, way, MAX_COLS, [x.a, x.b], [y.a, y.b]);
  if (x.kind === "name" && y.kind === "name") return x.name.toLowerCase() === y.name.toLowerCase();
  if (x.kind === "structured" && y.kind === "structured") return `${x.table}${x.body}`.toLowerCase().replace(/\s/gu, "") === `${y.table}${y.body}`.toLowerCase().replace(/\s/gu, "");
  return x.kind === "error" && y.kind === "error";
}

/** A target as an area where it is one: a cell is one of one cell, and A1:A1048576 the column A:A. */
function wholeOf(t: Target): Target {
  if (t.kind === "cell") return { kind: "area", a: t.a, b: t.a };
  if (t.kind !== "area") return t;
  const [top, bottom] = [Math.min(t.a.row.n, t.b.row.n), Math.max(t.a.row.n, t.b.row.n)];
  const [first, last] = [Math.min(t.a.col.n, t.b.col.n), Math.max(t.a.col.n, t.b.col.n)];
  if (top === 1 && bottom === MAX_ROWS) return { kind: "cols", a: t.a.col, b: t.b.col };
  if (first === 1 && last === MAX_COLS) return { kind: "rows", a: t.a.row, b: t.b.row };
  return t;
}

/** A formula that does not read, without its spaces; several areas as one, which one program joins by a comma, another by a tilde. */
const plain = (stored: string): string => stored.replace(/\s/gu, "").replaceAll("~", ",").toUpperCase();

/** What stands for a data table's formula in a file by a program that has none. */
const TABLES = /^(?:TABLE|MULTIPLE\.OPERATIONS)\(/iu;
export const isDataTable = (c: CellModel): boolean => c.formula !== null && (c.formula.storage === "data_table" || TABLES.test(c.formula.stored));

/** The maps read from the newer book to the older. */
function inverseOf({ old, now, sheets }: BookMaps): BookMaps {
  const byKey = new Map(old.sheets.map((s) => [s.key, s]));
  const back = new Map<SheetKey, { now: SheetModel; map: SheetMap }>();
  for (const [key, s] of sheets) {
    const was = byKey.get(key);
    if (was !== undefined) back.set(s.now.key, { now: was, map: inverseMap(s.map) });
  }
  return { old: now, now: old, sheets: back };
}

/**
 * How a newer formula stands to the older one of its cell. "longer", "shorter": it is the same but for an area with
 * lines more or fewer at an end, those that are new or gone there, as a sum over a list that got a last row.
 */
export type Sameness = "same" | "longer" | "shorter" | "other";

export class FormulaReader {
  readonly #there: OneWay;
  readonly #back: OneWay;

  constructor(maps: BookMaps) {
    this.#there = new OneWay(maps);
    this.#back = new OneWay(inverseOf(maps));
  }

  /** Of the formula `stored` on an older sheet and `now` on a newer one, wherever what it reads went. */
  sameness(stored: string, on: SheetKey, now: string, onNow: SheetKey): Sameness {
    const [there, back] = [this.#there.same(stored, on, now, onNow), this.#back.same(now, onNow, stored, on)];
    if (there || back) return there && back ? "same" : back ? "longer" : "shorter";
    return this.#there.same(stored, on, now, onNow, ["ends"]) ? "longer" : "other";
  }
}

class OneWay {
  readonly #maps: BookMaps;
  readonly #names: readonly [SheetNames, SheetNames];

  constructor(maps: BookMaps) {
    this.#maps = maps;
    this.#names = [namesOf(maps.old), namesOf(maps.now)];
  }

  same(stored: string, on: SheetKey, now: string, onNow: SheetKey, ways: readonly Way[] = ["cells", "places"]): boolean {
    const [x, y] = [tokenizeFormula(stored), tokenizeFormula(now)];
    if (!x.ok || !y.ok) return plain(stored) === plain(now);
    const [a, b] = [atomsOf(x.tokens, on, this.#names[0]), atomsOf(y.tokens, onNow, this.#names[1])];
    if (a.length !== b.length) return false;
    return ways.some((way) => a.every((p, k) => this.#sameAtom(p, b[k], way)));
  }

  #sameAtom(a: Atom, b: Atom | undefined, way: Way): boolean {
    if (b === undefined || a.kind !== b.kind) return false;
    if (a.kind === "word") return b.kind === "word" && a.says === b.says;
    if (b.kind !== "ref" || a.book !== b.book || a.sheets.length !== b.sheets.length) return false;
    const led = a.sheets.map((s) => (typeof s === "number" ? (this.#maps.sheets.get(s)?.now.key ?? null) : s));
    if (a.book === "" && !led.every((s, k) => s === b.sheets[k])) return false;
    if (a.book !== "" && !a.sheets.every((s, k) => String(s).toLowerCase() === String(b.sheets[k]).toLowerCase())) return false;
    const [only] = a.sheets;
    const map = a.book === "" && a.sheets.length === 1 && typeof only === "number" ? this.#maps.sheets.get(only)?.map : undefined;
    return sameTarget(map ?? UNMOVED_SHEET, way, a.target, b.target);
  }
}

/** What a formula reads of its own row alone, in the relative form: no other row, no other sheet. */
const OWN_ROW = /R(?:\[|\d)|!/u;

/** Whether two cells' formulas read as far from their own cells, so that one is the other filled along. */
export const filledAlike = (a: CellModel, b: CellModel): boolean => a.formula !== null && b.formula !== null && a.formula.relative === b.formula.relative;
const STEP = /R\[(-?\d+)\]C(?:\[(-?\d+)\])?/gu;
/** The cells of the row next to its own that a formula reads, as steps down and across; null for one that reads cells further off, or on another sheet. */
export function nextRowOf(c: CellModel): readonly (readonly [down: number, across: number])[] | null {
  const own = c.formula?.relative ?? "";
  const steps = [...own.matchAll(STEP)].map((m) => [Number(m[1]), Number(m[2] ?? 0)] as const);
  return own.includes("!") || steps.some(([down]) => Math.abs(down) !== 1) ? null : steps;
}
/** Whether the cell over a formula or under it goes on with it. */
export const isRepeatedIn = (s: SheetModel, c: CellModel): boolean => c.formula !== null && [-1, 1].some((by) => s.cells.get(c.at.row + by, c.at.col)?.formula?.relative === c.formula?.relative);
/** Whether such a formula can only read what it read: the cells of its own row, no column having moved. */
export const readsOwnRow = (c: CellModel): boolean => c.formula !== null && !OWN_ROW.test(c.formula.relative);
