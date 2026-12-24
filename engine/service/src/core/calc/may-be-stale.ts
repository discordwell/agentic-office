// Whether a workbook changed outside the tools can hold a stale result at all, told from the two versions without the
// engine, whose runs take most of the time of a large one. A result is stale only in a formula that kept it, text and
// all, while a cell it reads changed, at any depth; where every such formula was worked out again, as the spreadsheet
// programs save them, there is nothing for the engine to find. What this cannot tell from the cells counts as stale.
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import type { CellModel, FormulaInfo, SheetModel, WorkbookModel } from "../sml/index.ts";
import { affectedSet, graphOf } from "./affected.ts";
import { allCells, keyOf } from "./cells.ts";

const area = (r: RangeAt | null): string => (r === null ? "" : [r.top, r.left, r.bottom, r.right].join());
const sheetNames = (m: WorkbookModel): ReadonlyMap<SheetKey, string> => new Map(m.sheets.map((s) => [s.key, s.name]));

/** What a formula's answer hangs on beside the cells: the sheets' order, the names, the tables and how the book counts. */
function frame(m: WorkbookModel, among: ReadonlySet<string>): string {
  const names = sheetNames(m);
  // A program that writes the workbook anew lists its names in an order of its own.
  const listed = (rows: readonly unknown[][]): string[] => rows.map((r) => JSON.stringify(r)).sort();
  return JSON.stringify([
    m.sheets.flatMap((s) => (among.has(s.name) ? [s.name] : [])),
    listed(m.names.flatMap((n) => (n.builtin === null ? [[n.name, n.scope === null ? null : names.get(n.scope), n.formula]] : []))),
    listed(m.sheets.flatMap((s) => s.tables.map((t) => [s.name, t.name, area(t.range), t.header, t.totals, t.columns.map((c) => c.name)]))),
    [m.date1904, m.calc.iterate, m.calc.fullPrecision],
  ]);
}

const sameFormula = (a: FormulaInfo | null, b: FormulaInfo | null): boolean =>
  a === b || (a !== null && b !== null && a.stored === b.stored && a.storage === b.storage && area(a.spill) === area(b.spill));
const sameResult = (a: CellModel, b: CellModel): boolean => JSON.stringify(a.cached) === JSON.stringify(b.cached);
const same = (a: CellModel | undefined, b: CellModel | undefined): boolean =>
  a === b || (a !== undefined && b !== undefined && sameFormula(a.formula, b.formula) && sameResult(a, b));

/** Whether a formula and its result stand as they did, however the file stores the formula. */
const holdsAs = (c: CellModel, was: CellModel | undefined): boolean => was !== undefined && was.formula?.stored === c.formula?.stored && sameResult(c, was);

const cellsOf = (s: SheetModel | undefined): CellModel[] => (s === undefined ? [] : s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]));
const SEES_ROWS = /SUBTOTAL|AGGREGATE/iu;
const hidesRows = (m: WorkbookModel): boolean => m.sheets.some((s) => [...s.rows.values()].some((r) => r.hidden));

/** Whether a formula of `now` may hold a result that is not its own any more; `was` is the version the change was made on. */
export function mayBeStale(now: WorkbookModel, was: WorkbookModel): boolean {
  const formulas = [...allCells(now)].filter((c) => c.formula !== null);
  if (formulas.some((c) => c.cached === null)) return true;
  const sheets = new Map(was.sheets.map((s) => [s.name, s] as const));
  const old = new Map(now.sheets.map((s) => [s.key, sheets.get(s.name)?.cells] as const));
  const kept = new Set(formulas.filter((c) => holdsAs(c, old.get(c.at.sheet)?.get(c.at.row, c.at.col))));
  if (now === was || kept.size === 0) return false;
  if (frame(now, new Set(sheets.keys())) !== frame(was, new Set(sheets.keys())) || !now.calc.fullPrecision) return true;
  if ((hidesRows(now) || hidesRows(was)) && [...kept].some((c) => SEES_ROWS.test(c.formula?.stored ?? ""))) return true;
  const changed: CellAt[] = now.sheets.flatMap((s) => [
    ...cellsOf(s).filter((c) => !same(c, old.get(s.key)?.get(c.at.row, c.at.col))).map((c) => c.at),
    ...cellsOf(sheets.get(s.name)).filter((c) => s.cells.get(c.at.row, c.at.col) === undefined).map((c) => ({ ...c.at, sheet: s.key })),
  ]);
  if (changed.length === 0) return false;
  const reached = new Set(affectedSet(now, graphOf(now), changed).map(keyOf));
  return [...kept].some((c) => reached.has(keyOf(c.at)));
}

const CLOCK = /\b(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\s*\(/iu;
/** A formula that Excel shared with its neighbours is the same one written out in full, as openpyxl writes it. */
const kindOf = (f: FormulaInfo): string => (f.storage.startsWith("shared_") ? "plain" : f.storage);
/** Whether a cell holds what it held; a formula whose stored result a program left out holds it still. */
function holdsStill(c: CellModel | undefined, was: CellModel | undefined): boolean {
  const [formula, before] = [c?.formula ?? null, was?.formula ?? null];
  if (formula === null || before === null) return formula === before && JSON.stringify(c?.cached ?? null) === JSON.stringify(was?.cached ?? null);
  const same = formula.stored === before.stored && kindOf(formula) === kindOf(before) && area(formula.spill) === area(before.spill);
  return same && (c?.cached == null || JSON.stringify(c.cached) === JSON.stringify(was?.cached ?? null));
}

/** The formula cells (keyOf) that come to what they came to in `was`: each holds the formula it held there, and nothing it reads, at any depth, is another. What cannot be told from the cells is not among them. */
export function untouched(now: WorkbookModel, was: WorkbookModel): ReadonlySet<string> {
  const sheets = new Map(was.sheets.map((s) => [s.name, s] as const));
  const formulas = [...allCells(now)].filter((c) => c.formula !== null);
  if (formulas.length === 0 || frame(now, new Set(sheets.keys())) !== frame(was, new Set(sheets.keys())) || !now.calc.fullPrecision || !was.calc.fullPrecision) return new Set();
  const hides = hidesRows(now) || hidesRows(was);
  const changed: CellAt[] = now.sheets.flatMap((s) => {
    const old = sheets.get(s.name);
    return [
      ...cellsOf(s).filter((c) => !holdsStill(c, old?.cells.get(c.at.row, c.at.col)) || CLOCK.test(c.formula?.stored ?? "") || (hides && SEES_ROWS.test(c.formula?.stored ?? ""))).map((c) => c.at),
      ...cellsOf(old).filter((c) => s.cells.get(c.at.row, c.at.col) === undefined && !holdsStill(undefined, c)).map((c) => ({ ...c.at, sheet: s.key })),
    ];
  });
  const reached = new Set(affectedSet(now, graphOf(now), changed).map(keyOf));
  return new Set(formulas.map((c) => keyOf(c.at)).filter((k) => !reached.has(k)));
}
