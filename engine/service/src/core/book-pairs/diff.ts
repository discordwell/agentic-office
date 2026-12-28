// What two workbooks differ in, sheet by sheet: rows, columns and cells, each older one held against the one it is now.
// A value that only the program which wrote the file spells its own way is the same: the 15th digit of a figure, a line
// end, a result of no letters stored as none.
import type { SheetKey } from "@agentic-office/types";
import { formatKind, rowsMoved, rowsNotIn, type Apart, type CellModel, type CellRows, type CellStore, type CellValue, type SheetModel, type Through, type WorkbookModel } from "../sml/index.ts";
import { filledAlike, FormulaReader, isDataTable, isRepeatedIn, nextRowOf, readsOwnRow, type BookMaps, type Sameness } from "./formulas.ts";
import type { Reordered } from "./line-map.ts";
import { sortsOf } from "./order.ts";
import { reasoned } from "./reasons.ts";
import { blankBy, isWithin, mapSheets, type AxisMap, type SheetMap, mapKnown, type KnownMoves, type Strip } from "./sheet-map.ts";
import { pairSheets } from "./sheets.ts";
import { FORMULA, signOf, textSign } from "./signs.ts";

export interface CellDiff {
  /** The cell in each file; undefined where it holds nothing there. */
  readonly old: CellModel | undefined;
  readonly now: CellModel | undefined;
  readonly was: { readonly row: number; readonly col: number };
  readonly is: { readonly row: number; readonly col: number };
  /** Its formula is the one it was, and what it comes to is another value. */
  readonly followed: boolean;
  /**
   * Its formula reads some lines more, or fewer, those that are new or gone at the end of what it reads: it follows them.
   * Fewer comes of itself where lines are taken out; more, somebody or some program wrote.
   */
  readonly grew: "longer" | "shorter" | null;
  /** It had a value and has none, though its formula is the one it was. */
  readonly emptied: boolean;
}
export interface SheetDiff {
  readonly old: SheetModel;
  readonly now: SheetModel;
  readonly map: SheetMap;
  /** Rows and columns of the newer sheet that are new, blank ones between others too, and filled ones that stood blank. */
  readonly rowsAdded: readonly number[];
  readonly colsAdded: readonly number[];
  /** Those of the older sheet that are gone, and filled ones that stand blank. */
  readonly rowsRemoved: readonly number[];
  readonly colsRemoved: readonly number[];
  /** Blocks of columns whose rows went elsewhere by themselves: a cell of theirs is held against the one it was. */
  readonly strips: readonly Strip[];
  /** Rows and columns that stand in another order, a sorted list once. */
  readonly sorts: { readonly rows: readonly Reordered[]; readonly cols: readonly Reordered[] };
  /** Row by row of the newer sheet. */
  readonly cells: readonly CellDiff[];
  /** The rows of each sheet that the other does not hold as they went: nothing else is to be told of any other. */
  readonly apart: Apart;
  /** Of what diffWithin finds: the part of the sheet it is, and which columns of the newer sheet are of it. */
  readonly part?: { readonly name: string; readonly isIn: (col: number) => boolean };
}
export interface BookDiff extends BookMaps {
  /**
   * Results that differ though nothing they read does: the program that wrote the newer file works them out its own way,
   * or they are of the day and the hour. They stand in no sheet's `cells`.
   */
  readonly unreasoned: readonly CellDiff[];
  readonly sheetsAdded: readonly SheetModel[];
  readonly sheetsRemoved: readonly SheetModel[];
  /** In the newer book's order. */
  readonly sheetsKept: readonly SheetDiff[];
  /** No formula of this one of the two has a value, though the other's have: a program wrote it that works none out. */
  readonly without: "old" | "now" | null;
}

/** Cells with something in them, whoever put it there. */
const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (signOf(c) !== "" || (c.cached !== null && !(c.cached.kind === "text" && c.cached.s === "")));

/** Whether another cell's formula, or a pivot table, puts in the cell what it shows. */
const isShownFrom = (c: CellModel): boolean => c.role === "pivot_cell" || (c.role !== "own" && c.formula === null);

/** Whether a merge hides a cell under its first one: what a program leaves of it nobody sees. */
export const isUnder = (s: SheetModel, at: { readonly row: number; readonly col: number }): boolean =>
  mergesIn(s).get(at.row)?.some((m) => at.col >= m.left && at.col <= m.right && (at.row > m.top || at.col > m.left)) === true;

const MERGES = new WeakMap<SheetModel, ReadonlyMap<number, SheetModel["merges"]>>();
/** The merges over each row that holds a cell. */
export function mergesIn(s: SheetModel): ReadonlyMap<number, SheetModel["merges"]> {
  const had = MERGES.get(s);
  if (had !== undefined) return had;
  const out = new Map<number, SheetModel["merges"][number][]>();
  const rows = s.cells.rowNumbers();
  for (const m of s.merges) {
    let [lo, hi] = [0, rows.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((rows[mid] ?? 0) < m.top) lo = mid + 1;
      else hi = mid;
    }
    for (let k = lo; k < rows.length && (rows[k] ?? 0) <= m.bottom; k++) {
      const list = out.get(rows[k] ?? 0);
      if (list === undefined) out.set(rows[k] ?? 0, [m]);
      else list.push(m);
    }
  }
  MERGES.set(s, out);
  return out;
}

/** How far apart two programs' results of one formula are and still the same figure. */
const RESULT = 1e-9;
/** How far apart a typed figure is that a program wrote with one digit less. */
const TYPED = 1e-14;
/** Whether two typed figures are one, of which a program wrote the last digit otherwise, or a time to the thousandth of a second. */
export const sameFigure = (a: number, b: number): boolean => near(a, b, TYPED) || Math.abs(a - b) < MOMENT;
const near = (a: number, b: number, by: number): boolean => a === b || Math.abs(a - b) <= by * Math.max(Math.abs(a), Math.abs(b)) || (by === RESULT && Math.abs(a - b) < 1e-12);

const empty = (v: CellValue | null): boolean => v === null || (v.kind === "text" && v.s === "");
/** A result as a figure: some programs store TRUE as 1. */
const figure = (v: CellValue | null): number | null => (v?.kind === "number" ? v.n : v?.kind === "bool" ? Number(v.b) : null);
export function sameResult(a: CellValue | null, b: CellValue | null): boolean {
  if (empty(a) || empty(b)) return empty(a) && empty(b);
  const [x, y] = [figure(a), figure(b)];
  if (x !== null && y !== null) return near(x, y, RESULT);
  if (a?.kind === "text" && b?.kind === "text") return textSign(a.s) === textSign(b.s);
  return JSON.stringify(a) === JSON.stringify(b);
}

/** A thousandth of a second, in days: what a program keeps of a day and its time at the finest. */
const MOMENT = 1.2e-8;

/** Whether two typed cells hold the same; `isDay`: they hold a day or a time. */
export function sameTyped(a: CellModel, b: CellModel, isDay: boolean): boolean {
  if (signOf(a) === signOf(b)) return true;
  if (a.input.kind !== "number" || b.input.kind !== "number") return false;
  return near(a.input.n, b.input.n, TYPED) || (isDay && Math.abs(a.input.n - b.input.n) < MOMENT);
}

const hasResults = (m: WorkbookModel): boolean | null => {
  let any = false;
  for (const s of m.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        if (c.formula === null) continue;
        any = true;
        if (c.cached !== null) return true;
      }
  return any ? false : null;
};

class SheetReader {
  readonly #reader: FormulaReader;
  readonly #a: SheetModel;
  readonly #b: SheetModel;
  readonly #map: SheetMap;
  readonly #noValues: boolean;
  /** Whether a formula of another row can be told by its text alone: nothing moved in the whole book. */
  readonly #still: boolean;

  readonly #apart: Apart;

  constructor(reader: FormulaReader, a: SheetModel, b: SheetModel, map: SheetMap, still: boolean, noValues: boolean, isDay: (c: CellModel) => boolean, apart: Apart) {
    this.#apart = apart;
    this.#isDay = isDay;
    this.#reader = reader;
    this.#a = a;
    this.#b = b;
    this.#map = map;
    this.#still = still;
    this.#noValues = noValues;
  }

  readonly #isDay: (c: CellModel) => boolean;

  #sameness(x: CellModel, y: CellModel): Sameness {
    const [a, b] = [x.formula, y.formula];
    if (a === null || b === null) return "other";
    if (this.#still && a.stored === b.stored) return "same";
    const isFilled = filledAlike(x, y);
    if (isFilled && this.#map.cols.same && readsOwnRow(x)) return "same";
    // One that goes on from the row over it, as a balance does, is filled down once more where that row went or another came.
    if (isFilled && this.#map.cols.same && isRepeatedIn(this.#a, x) && isRepeatedIn(this.#b, y) && this.#goesOn(x, y)) return "same";
    // A row that a sort moved reads as far from itself as before.
    if (isFilled && (!this.#map.rows.stays(x.at.row) || (this.#strips.length > 0 && x.at.row !== y.at.row))) return "same";
    return this.#reader.sameness(a.stored, x.at.sheet, b.stored, y.at.sheet);
  }

  /** Whether a formula goes on from the row next to it in both sheets: something stands there in the one where it does in the other. */
  #goesOn(x: CellModel, y: CellModel): boolean {
    const steps = nextRowOf(x);
    const next = (s: SheetModel, c: CellModel, [down, across]: readonly [number, number]): boolean => holds(s.cells.get(c.at.row + down, c.at.col + across));
    return steps !== null && steps.length > 0 && steps.every((step) => next(this.#a, x, step) === next(this.#b, y, step));
  }

  cell(x: CellModel | undefined, y: CellModel | undefined, was: CellDiff["was"], is: CellDiff["is"]): CellDiff | null {
    const [a, b] = [holds(x) ? x : undefined, holds(y) ? y : undefined];
    if (a === undefined && b === undefined) return null;
    const d = { old: a, now: b, was, is, followed: false, grew: null, emptied: false };
    const isShown = (c: CellModel | undefined): boolean => c === undefined || signOf(c) === "" || isDataTable(c);
    // What another cell's array, a data table or a pivot shows in it, as a program that has none of these leaves it too.
    if (isShown(a) && isShown(b)) return this.#noValues || sameResult(a?.cached ?? null, b?.cached ?? null) ? null : { ...d, followed: true, emptied: b?.cached == null };
    if (a === undefined || b === undefined) return isUnder(this.#a, was) && isUnder(this.#b, is) ? null : d;
    const [x_, y_] = [signOf(a), signOf(b)];
    if (x_ === "" || y_ === "") return sameResult(a.cached, b.cached) ? null : d;
    if (x_ !== FORMULA || y_ !== FORMULA) return sameTyped(a, b, this.#isDay(a)) ? null : d;
    const sameness = this.#sameness(a, b);
    if (sameness === "other") return d;
    const isSame = this.#noValues || sameResult(a.cached, b.cached);
    return isSame && sameness === "same" ? null : { ...d, followed: true, grew: sameness === "same" ? null : sameness, emptied: !isSame && b.cached === null };
  }

  get #strips(): readonly Strip[] {
    return this.#map.strips ?? [];
  }

  /** The cells of a row of one of the two sheets, `row` of it, with those of a block that went by itself from where that has them. */
  #across(of: "old" | "now", row: number | null, own: (rows: AxisMap) => number | null): readonly CellModel[] {
    const strips = this.#strips;
    const s = (of === "old" ? this.#a : this.#b).cells;
    const all = row === null ? [] : s.row(row);
    if (strips.length === 0) return all;
    const isIn = (c: CellModel, x: Strip): boolean => isWithin(x[of], c.at.col);
    return [...all.filter((c) => !strips.some((x) => isIn(c, x))), ...strips.flatMap((x) => { const at = own(x.rows); return at === null ? [] : s.row(at).filter((c) => isIn(c, x)); })].sort((x, y) => x.at.col - y.at.col);
  }

  /**
   * The cells of rows that are gone from one block, or from the columns of none, while others of the row still stand.
   * `isMet`: a row of the newer sheet whose cells were held against those of the older.
   */
  #goneIn(isTold: (row: number, col: number) => boolean, isMet: (row: number) => boolean): CellDiff[] {
    const strips = this.#strips;
    if (strips.length === 0) return [];
    const rowsAt = (col: number): AxisMap => strips.find((x) => isWithin(x.old, col))?.rows ?? this.#map.rows;
    return this.#a.cells.rowNumbers().flatMap((row) =>
      this.#a.cells.row(row).flatMap((c) => {
        const to = rowsAt(c.at.col).to(row);
        return (to !== null && isMet(to)) || isTold(row, c.at.col) ? [] : (this.cell(c, undefined, { row, col: c.at.col }, { row: to ?? row, col: this.#map.cols.to(c.at.col) ?? c.at.col }) ?? []);
      }),
    );
  }

  /** `known`: the columns that are new and gone, where they are known. */
  diff(known?: Pick<SheetDiff, "colsAdded" | "colsRemoved">): SheetDiff {
    const { rows, cols } = this.#map;
    const [a, b] = [this.#a.cells, this.#b.cells];
    const strips = this.#strips;
    // What a pivot table or an array shows is told cell by cell: it comes and goes with what these read.
    const fills = (c: CellModel): boolean => !isShownFrom(c) && holds(c);
    const shows = (s: SheetModel["cells"], r: number): boolean => s.row(r).some((c) => isShownFrom(c) && holds(c));
    const holdsOwn = (s: SheetModel["cells"], r: number | null): boolean => r !== null && s.row(r).some(holds);
    const [rowsOld, rowsNow] = [this.#apart.was, this.#apart.now];
    const colsAdded = known === undefined ? this.#newCols(this.#a, this.#b, rowsNow, (c) => cols.from(c), (r) => holdsOwn(a, rows.from(r))) : [...known.colsAdded];
    const colsRemoved = known === undefined ? this.#newCols(this.#b, this.#a, rowsOld, (c) => cols.to(c), (r) => holdsOwn(b, rows.to(r))) : [...known.colsRemoved];
    const [skipNow, skipOld] = [new Set(colsAdded), new Set(colsRemoved)];
    const [rowsAdded, rowsRemoved]: [number[], number[]] = [[], []];
    const cells: CellDiff[] = [];
    // A row read as the same one in both says the same, where nothing moved that its formulas read.
    const isStill = rows.same && cols.same;
    const isSame = (r: number): boolean => {
      const own = isStill && strips.every((x) => x.rows.from(r) === r) ? a.same(r) : undefined;
      return own !== undefined && own === b.same(r) && (this.#still || b.row(r).every((c) => c.formula === null || readsOwnRow(c)));
    };
    // Where nothing moved in the whole book, only the rows that are not the same are looked at.
    const isWhole = isStill && this.#still && strips.length === 0;
    for (const r of isWhole ? rowsNotIn(b, a) : rowsNow) {
      if (isSame(r)) continue;
      const was = rows.from(r);
      const list = b.row(r);
      const old = this.#across("old", was, (x) => x.from(r));
      const inPivot = shows(b, r) || (was !== null && shows(a, was));
      if (!inPivot && !list.some(fills)) continue;
      // One that is new in a block that went by itself is no new row where the cells of another stood in its place.
      if (!inPivot && !old.some(fills) && (strips.length === 0 || was === null || !a.row(was).some(fills))) {
        rowsAdded.push(r);
        continue;
      }
      // One that is new in a block that went by itself, or beside one, stood nowhere: row 0.
      const wasRow = (col: number): number => (strips.find((x) => isWithin(x.now, col))?.rows ?? rows).from(r) ?? 0;
      if (cols.same && skipNow.size === 0 && skipOld.size === 0) {
        let [i, j] = [0, 0];
        while (i < old.length || j < list.length) {
          const [x, y] = [old[i], list[j]];
          const col = Math.min(x?.at.col ?? Infinity, y?.at.col ?? Infinity);
          const [p, q] = [x?.at.col === col ? old[i++] : undefined, y?.at.col === col ? list[j++] : undefined];
          const d = this.cell(p, q, { row: wasRow(col), col }, { row: r, col });
          if (d !== null) cells.push(d);
        }
        continue;
      }
      const found: CellDiff[] = [];
      for (const y of list) {
        const col = cols.from(y.at.col);
        if (col === null || skipNow.has(y.at.col)) continue;
        const row = wasRow(y.at.col);
        const d = this.cell(a.get(row, col), y, { row, col }, { row: r, col: y.at.col });
        if (d !== null) found.push(d);
      }
      for (const x of old) {
        const col = cols.to(x.at.col);
        if (col === null || skipOld.has(x.at.col) || b.get(r, col) !== undefined) continue;
        const d = this.cell(x, undefined, { row: x.at.row, col: x.at.col }, { row: r, col });
        if (d !== null) found.push(d);
      }
      cells.push(...found.sort((x, y) => x.is.col - y.is.col));
    }
    for (const r of isWhole ? rowsNotIn(a, b) : rowsOld) {
      if (isSame(r)) continue;
      const is = rows.to(r);
      if (!shows(a, r) && a.row(r).some(fills) && !this.#across("now", is, (x) => x.to(r)).some(fills) && (is === null || (!shows(b, is) && !b.row(is).some(fills)))) rowsRemoved.push(r);
    }
    const told = new Set(rowsRemoved);
    for (const d of this.#goneIn((r, c) => told.has(r) || skipOld.has(c), (r) => shows(b, r) || b.row(r).some(fills))) cells.push(d);
    const last = (s: SheetModel): number => s.used?.bottom ?? 0;
    if (!rows.same) {
      const [news, gone] = [new Set(rowsAdded), new Set(rowsRemoved)];
      for (let r = 1; r < last(this.#b); r++) if (rows.from(r) === null && !news.has(r) && b.row(r).every((c) => !holds(c))) rowsAdded.push(r);
      for (let r = 1; r < last(this.#a); r++) if (rows.to(r) === null && !gone.has(r) && a.row(r).every((c) => !holds(c))) rowsRemoved.push(r);
    }
    if (!cols.same && known === undefined) {
      // Blank columns between others are told as rows are, and those whose every cell stands in a row that is new too.
      const more = (s: SheetModel, told: readonly number[], other: (c: number) => number | null): number[] => {
        const news = new Set(told);
        return Array.from({ length: s.used?.right ?? 0 }, (_, k) => k + 1).filter((c) => other(c) === null && !news.has(c));
      };
      colsAdded.push(...more(this.#b, colsAdded, (c) => cols.from(c)));
      colsRemoved.push(...more(this.#a, colsRemoved, (c) => cols.to(c)));
    }
    return { old: this.#a, now: this.#b, map: this.#map, strips, rowsAdded, colsAdded, rowsRemoved, colsRemoved, sorts: { rows: sortsOf(this.#a, this.#b, rows), cols: cols.reordered }, cells, apart: this.#apart };
  }

  /**
   * The filled columns of `now` that `old` has not: those put in between others, and those written where a blank one was, but
   * for a lone cell there, which is a cell. A cell in a row that is new is the row's: `isOld` tells of the others.
   * `rowsOfNow`: those to look at.
   */
  #newCols(old: SheetModel, now: SheetModel, rowsOfNow: readonly number[], from: (c: number) => number | null, isOld: (row: number) => boolean): number[] {
    const { rows, cols } = this.#map;
    const blank = new Map<number, boolean>();
    /** Whether the older sheet holds nothing in a column of its own; the first cell of it that is filled tells. */
    const isBlank = (col: number): boolean => {
      const known = blank.get(col);
      if (known !== undefined) return known;
      const is = !old.cells.rowNumbers().some((r) => holds(old.cells.get(r, col)));
      blank.set(col, is);
      return is;
    };
    const count = new Map<number, number>();
    for (const r of rowsOfNow) {
      // A row that is the same in both has nothing in a column that is blank in one.
      const own = rows.same && cols.same ? now.cells.same(r) : undefined;
      if ((own !== undefined && own === old.cells.same(r)) || !isOld(r)) continue;
      for (const c of now.cells.row(r)) {
        const was = from(c.at.col);
        if ((was === null || isBlank(was)) && holds(c) && !isShownFrom(c)) count.set(c.at.col, (count.get(c.at.col) ?? 0) + 1);
      }
    }
    return [...count]
      .filter(([c, n]) => from(c) === null || (n > 1 && old.used !== null))
      .map(([c]) => c)
      .sort((x, y) => x - y);
  }
}

/** The sheet with only the cells of some columns. */
function columnsOf(s: SheetModel, isIn: (col: number) => boolean): SheetModel {
  const rows = new Map<number, readonly CellModel[]>();
  let [left, right, count] = [Infinity, 0, 0];
  for (const r of s.cells.rowNumbers()) {
    const own = s.cells.row(r).filter((c) => isIn(c.at.col));
    const [first, last] = [own[0], own.at(-1)];
    if (first === undefined || last === undefined) continue;
    rows.set(r, own);
    count += own.length;
    [left, right] = [Math.min(left, first.at.col), Math.max(right, last.at.col)];
  }
  const all = [...rows.keys()];
  const held: CellRows = { get: (r, c) => (isIn(c) ? s.cells.get(r, c) : undefined), row: (r) => rows.get(r) ?? [], rowNumbers: () => all, count };
  const cells: CellStore = { ...held, parts: [held], same: (r) => s.cells.same(r), where: (r, c) => (isIn(c) ? s.cells.where(r, c) : undefined), pieceOf: (r) => s.cells.pieceOf(r) };
  return { ...s, cells, used: all.length === 0 ? null : { sheet: s.key, top: all[0] ?? 1, left, bottom: all.at(-1) ?? 1, right } };
}

const allOf = (old: SheetModel, now: SheetModel): Apart => ({ was: old.cells.rowNumbers(), now: now.cells.rowNumbers() });

/** What a sheet of `d` differs in within the columns that `part` and `isInOld` say, their rows being led by `rows`. */
export function diffWithin(d: BookDiff, s: SheetDiff, part: NonNullable<SheetDiff["part"]>, isInOld: (col: number) => boolean, rows: AxisMap): SheetDiff {
  const [old, now] = [columnsOf(s.old, isInOld), columnsOf(s.now, part.isIn)];
  const isBlank = (of: SheetModel) => (n: number): boolean => !of.cells.row(n).some((c) => signOf(c) !== "");
  const reader = new SheetReader(new FormulaReader(d), old, now, { rows: blankBy(rows, isBlank(old), isBlank(now)), cols: s.map.cols }, false, d.without !== null, isDayIn(d.old), allOf(old, now));
  return { ...reader.diff({ colsAdded: s.colsAdded.filter(part.isIn), colsRemoved: s.colsRemoved.filter(isInOld) }), part };
}
const isDayIn = (m: WorkbookModel) => (c: CellModel): boolean => /^(?:date|time)$/u.test(formatKind(m.styles.xf(c.xf)?.code ?? "General"));

/** `known`: where the lines of a sheet went, by whoever moved them and worked its formulas out; null for one to be told by what stands in it. */
export function diffBooks(old: WorkbookModel, now: WorkbookModel, known?: (old: SheetModel, now: SheetModel) => KnownMoves | null): BookDiff {
  if (known !== undefined) return diffOf(old, now, known, null);
  // A join asks for what each side did, and its caller for the words of it.
  const had = DIFFS.get(old)?.get(now);
  if (had !== undefined) return had;
  const [was, is] = [hasResults(old), hasResults(now)];
  const made = diffOf(old, now, () => null, was === true && is === false ? "now" : was === false && is === true ? "old" : null);
  const by = DIFFS.get(old) ?? new WeakMap<WorkbookModel, BookDiff>();
  DIFFS.set(old, by.set(now, made));
  return made;
}
const DIFFS = new WeakMap<WorkbookModel, WeakMap<WorkbookModel, BookDiff>>();

function diffOf(old: WorkbookModel, now: WorkbookModel, known: (old: SheetModel, now: SheetModel) => KnownMoves | null, without: BookDiff["without"]): BookDiff {
  const paired = pairSheets(old, now);
  const kept = new Map([...paired].map(([a, b]): [SheetModel, { a: SheetModel; map: SheetMap }] => { const by = known(a, b); return [b, { a, map: by === null ? mapSheets(a, b) : mapKnown(a, b, by) }]; }));
  const sheets = new Map<SheetKey, { now: SheetModel; map: SheetMap }>([...kept].map(([b, { a, map }]) => [a.key, { now: b, map }]));
  const maps: BookMaps = { old, now, sheets };
  const reader = new FormulaReader(maps);
  const isStill = (m: AxisMap): boolean => m.same;
  const still = [...kept].every(([b, { a, map }]) => a.name === b.name && isStill(map.rows) && isStill(map.cols) && map.strips === undefined);
  const isDay = isDayIn(old);
  /** Where the rows of a sheet went that kept their order, with all their columns. */
  const rowsTo = (key: SheetKey): Through | null => {
    const map = sheets.get(key)?.map;
    return map === undefined || !map.cols.same || map.rows.reordered.length > 0 || map.strips !== undefined ? null : (n) => map.rows.to(n);
  };
  // A sheet that is no worksheet, as one of an old macro, no person puts in or takes out by itself: a program lost it.
  const sheetsAdded = now.sheets.filter((s) => !kept.has(s) && s.part !== null);
  const sheetsRemoved = old.sheets.filter((s) => !paired.has(s) && s.part !== null);
  const sheetsKept = now.sheets.flatMap((b) => {
    const k = kept.get(b);
    return k === undefined ? [] : [new SheetReader(reader, k.a, b, k.map, still, without !== null, isDay, still ? allOf(k.a, b) : rowsMoved(k.a, b, old, rowsTo)).diff()];
  });
  const isReasoned = reasoned(old, now, sheetsKept, sheetsRemoved, sheetsAdded, sheetsKept.some((s) => s.old.name !== s.now.name));
  return {
    ...maps,
    sheetsAdded,
    sheetsRemoved,
    sheetsKept: sheetsKept.map((s) => ({ ...s, cells: s.cells.filter((c) => !c.followed || c.grew !== null || isReasoned(c)) })),
    unreasoned: sheetsKept.flatMap((s) => s.cells.filter((c) => c.followed && c.grew === null && !isReasoned(c))),
    without,
  };
}
