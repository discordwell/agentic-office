// What two workbooks differ in, sheet by sheet: rows, columns and cells, each older one held against the one it is now.
// A value that only the program which wrote the file spells its own way is the same: the 15th digit of a figure, a line
// end, a result of no letters stored as none.
import type { SheetKey } from "@agentic-office/types";
import { formatKind, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { filledAlike, FormulaReader, isDataTable, readsOwnRow, type BookMaps } from "./formulas.ts";
import type { Reordered } from "./line-map.ts";
import { sortsOf } from "./order.ts";
import { reasoned } from "./reasons.ts";
import { mapSheets, type AxisMap, type SheetMap } from "./sheet-map.ts";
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
  /** It had a value and has none, though its formula is the one it was. */
  readonly emptied: boolean;
}
export interface SheetDiff {
  readonly old: SheetModel;
  readonly now: SheetModel;
  readonly map: SheetMap;
  /** Filled rows and columns of the newer sheet that are new, or that stood blank. */
  readonly rowsAdded: readonly number[];
  readonly colsAdded: readonly number[];
  /** Filled ones of the older sheet that are gone, or stand blank. */
  readonly rowsRemoved: readonly number[];
  readonly colsRemoved: readonly number[];
  /** Rows and columns that stand in another order, a sorted list once. */
  readonly sorts: { readonly rows: readonly Reordered[]; readonly cols: readonly Reordered[] };
  /** Row by row of the newer sheet. */
  readonly cells: readonly CellDiff[];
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
  /** No formula of the newer book has a value, though the older one's have: a program wrote it that works none out. */
  readonly valuesGone: boolean;
}

/** Cells with something in them, whoever put it there. */
const holds = (c: CellModel | undefined): c is CellModel => c !== undefined && (signOf(c) !== "" || (c.cached !== null && !(c.cached.kind === "text" && c.cached.s === "")));

/** How far apart two programs' results of one formula are and still the same figure. */
const RESULT = 1e-9;
/** How far apart a typed figure is that a program wrote with one digit less. */
const TYPED = 1e-14;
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
  readonly #valuesGone: boolean;
  /** Whether a formula of another row can be told by its text alone: nothing moved in the whole book. */
  readonly #still: boolean;

  constructor(reader: FormulaReader, a: SheetModel, b: SheetModel, map: SheetMap, still: boolean, valuesGone: boolean, isDay: (c: CellModel) => boolean) {
    this.#isDay = isDay;
    this.#reader = reader;
    this.#a = a;
    this.#b = b;
    this.#map = map;
    this.#still = still;
    this.#valuesGone = valuesGone;
  }

  readonly #isDay: (c: CellModel) => boolean;

  #sameFormula(x: CellModel, y: CellModel): boolean {
    const [a, b] = [x.formula, y.formula];
    if (a === null || b === null) return false;
    if (this.#still && a.stored === b.stored) return true;
    const isFilled = filledAlike(x, y);
    if (isFilled && this.#map.cols.same && readsOwnRow(x)) return true;
    if (this.#reader.same(a.stored, x.at.sheet, b.stored, y.at.sheet)) return true;
    // A row that a sort moved reads as far from itself as before.
    return isFilled && !this.#map.rows.stays(x.at.row);
  }

  cell(x: CellModel | undefined, y: CellModel | undefined, was: CellDiff["was"], is: CellDiff["is"]): CellDiff | null {
    const [a, b] = [holds(x) ? x : undefined, holds(y) ? y : undefined];
    if (a === undefined && b === undefined) return null;
    const d = { old: a, now: b, was, is, followed: false, emptied: false };
    const isShown = (c: CellModel | undefined): boolean => c === undefined || signOf(c) === "" || isDataTable(c);
    // What another cell's array, a data table or a pivot shows in it, as a program that has none of these leaves it too.
    if (isShown(a) && isShown(b)) return this.#valuesGone || sameResult(a?.cached ?? null, b?.cached ?? null) ? null : { ...d, followed: true, emptied: b?.cached == null };
    if (a === undefined || b === undefined) return d;
    const [x_, y_] = [signOf(a), signOf(b)];
    if (x_ === "" || y_ === "") return sameResult(a.cached, b.cached) ? null : d;
    if (x_ !== FORMULA || y_ !== FORMULA) return sameTyped(a, b, this.#isDay(a)) ? null : d;
    if (!this.#sameFormula(a, b)) return d;
    return this.#valuesGone || sameResult(a.cached, b.cached) ? null : { ...d, followed: true, emptied: b.cached === null };
  }

  diff(): SheetDiff {
    const { rows, cols } = this.#map;
    const [a, b] = [this.#a.cells, this.#b.cells];
    // What a pivot table shows is told cell by cell: it comes and goes with what the table counts.
    const fills = (c: CellModel): boolean => c.role !== "pivot_cell" && holds(c);
    const shows = (s: SheetModel["cells"], r: number): boolean => s.row(r).some((c) => c.role === "pivot_cell" && holds(c));
    const colsAdded = this.#newCols(this.#a, this.#b, (c) => cols.from(c));
    const colsRemoved = this.#newCols(this.#b, this.#a, (c) => cols.to(c));
    const [skipNow, skipOld] = [new Set(colsAdded), new Set(colsRemoved)];
    const [rowsAdded, rowsRemoved]: [number[], number[]] = [[], []];
    const cells: CellDiff[] = [];
    for (const r of b.rowNumbers()) {
      const was = rows.from(r);
      const list = b.row(r);
      const old = was === null ? [] : a.row(was);
      const inPivot = shows(b, r) || (was !== null && shows(a, was));
      if (!inPivot && !list.some(fills)) continue;
      if (!inPivot && !old.some(fills)) {
        rowsAdded.push(r);
        continue;
      }
      if (was === null) continue;
      if (cols.same && skipNow.size === 0 && skipOld.size === 0) {
        let [i, j] = [0, 0];
        while (i < old.length || j < list.length) {
          const [x, y] = [old[i], list[j]];
          const col = Math.min(x?.at.col ?? Infinity, y?.at.col ?? Infinity);
          const [p, q] = [x?.at.col === col ? old[i++] : undefined, y?.at.col === col ? list[j++] : undefined];
          const d = this.cell(p, q, { row: was, col }, { row: r, col });
          if (d !== null) cells.push(d);
        }
        continue;
      }
      const found: CellDiff[] = [];
      for (const y of list) {
        const col = cols.from(y.at.col);
        if (col === null || skipNow.has(y.at.col)) continue;
        const d = this.cell(a.get(was, col), y, { row: was, col }, { row: r, col: y.at.col });
        if (d !== null) found.push(d);
      }
      for (const x of old) {
        const col = cols.to(x.at.col);
        if (col === null || skipOld.has(x.at.col) || b.get(r, col) !== undefined) continue;
        const d = this.cell(x, undefined, { row: was, col: x.at.col }, { row: r, col });
        if (d !== null) found.push(d);
      }
      cells.push(...found.sort((x, y) => x.is.col - y.is.col));
    }
    for (const r of a.rowNumbers()) {
      const is = rows.to(r);
      if (!shows(a, r) && a.row(r).some(fills) && (is === null || (!shows(b, is) && !b.row(is).some(fills)))) rowsRemoved.push(r);
    }
    return { old: this.#a, now: this.#b, map: this.#map, rowsAdded, colsAdded, rowsRemoved, colsRemoved, sorts: { rows: sortsOf(this.#b, rows), cols: cols.reordered }, cells };
  }

  /**
   * The filled columns of `now` that `old` has not: those put in between others, and those written past its last one, but
   * for a lone cell there, which is a cell.
   */
  #newCols(old: SheetModel, now: SheetModel, from: (c: number) => number | null): number[] {
    const count = new Map<number, number>();
    const right = old.used?.right ?? 0;
    const wide = (now.used?.right ?? 0) > right;
    if (!wide && this.#map.cols.same) return [];
    for (const r of now.cells.rowNumbers())
      for (const c of now.cells.row(r)) if (holds(c) && c.role !== "pivot_cell") count.set(c.at.col, (count.get(c.at.col) ?? 0) + 1);
    return [...count]
      .filter(([c, n]) => { const was = from(c); return was === null || (was > right && right > 0 && n > 1); })
      .map(([c]) => c)
      .sort((x, y) => x - y);
  }
}

export function diffBooks(old: WorkbookModel, now: WorkbookModel): BookDiff {
  const paired = pairSheets(old, now);
  const kept = new Map([...paired].map(([a, b]) => [b, { a, map: mapSheets(a, b) }]));
  const sheets = new Map<SheetKey, { now: SheetModel; map: SheetMap }>([...kept].map(([b, { a, map }]) => [a.key, { now: b, map }]));
  const maps: BookMaps = { old, now, sheets };
  const reader = new FormulaReader(maps);
  const isStill = (m: AxisMap): boolean => m.same;
  const still = [...kept].every(([b, { a, map }]) => a.name === b.name && isStill(map.rows) && isStill(map.cols));
  const valuesGone = hasResults(now) === false && hasResults(old) === true;
  const isDay = (c: CellModel): boolean => /^(?:date|time)$/u.test(formatKind(old.styles.xf(c.xf)?.code ?? "General"));
  const sheetsAdded = now.sheets.filter((s) => !kept.has(s));
  const sheetsRemoved = old.sheets.filter((s) => !paired.has(s));
  const sheetsKept = now.sheets.flatMap((b) => {
    const k = kept.get(b);
    return k === undefined ? [] : [new SheetReader(reader, k.a, b, k.map, still, valuesGone, isDay).diff()];
  });
  const has = reasoned(old, now, sheetsKept, sheetsAdded.length + sheetsRemoved.length > 0);
  return {
    ...maps,
    sheetsAdded,
    sheetsRemoved,
    sheetsKept: sheetsKept.map((s) => ({ ...s, cells: s.cells.filter((c) => !c.followed || has(c)) })),
    unreasoned: sheetsKept.flatMap((s) => s.cells.filter((c) => c.followed && !has(c))),
    valuesGone,
  };
}
