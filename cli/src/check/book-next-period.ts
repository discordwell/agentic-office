// The next month, quarter or year put after the last of a sheet, as a script that writes values and formulas into the
// empty column beside them leaves it: 6543732 beside 6,592,563, and 2026-11-30 over it beside Oct-26. Whoever reads the
// row sees where the old sheet ended. Said only where the heading goes on from the three before it, and of a cell whose
// three neighbours share one number format: another column has a form of its own.
import { colsNow, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { DAY_NAMES } from "@agentic-office/service/ao";
import { isFilled, shownText } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { codeOf, plain } from "./book-columns.ts";
import type { BookLook } from "./parts.ts";

/** The columns before it that show how the sheet goes on. */
const BEFORE = 3;
/** The days by which one month, quarter or year is longer than the last. */
const UNEVEN = 4;
/** Cells whose looks are quoted. */
const QUOTED = 2;

const at = ({ at: { row, col } }: CellModel): string => `${columnLetters(col)}${row}`;
const valueOf = (c: CellModel): number | null => {
  const v = c.formula === null ? c.input : c.cached;
  return v?.kind === "number" ? v.n : null;
};
/** "Oct 2026" and "Nov 2026", "Q1" and "Q2" alike: a month's name as M, a number as 0; null for words that name no time. */
function shapeOf(c: CellModel): string | null {
  if (c.input.kind !== "text" || c.formula !== null) return null;
  const shape = c.input.s.trim().toLowerCase().replace(/\p{L}+/gu, (w) => (DAY_NAMES.has(w) ? "M" : w)).replace(/\d+/gu, "0");
  return /[M0]/u.test(shape) ? shape : null;
}

/** Whether a heading `gap` columns past those before it, the last of them first, goes on from them: a day at the same step, or words of one shape. */
function goesOn(model: WorkbookModel, head: CellModel, before: readonly CellModel[], gap: number): boolean {
  const all = [head, ...before];
  const shapes = new Set(all.map(shapeOf));
  if (!shapes.has(null)) return shapes.size === 1 && new Set(all.map((c) => (c.input.kind === "text" ? c.input.s : ""))).size === all.length;
  const days = all.map(valueOf);
  const years = days.every((d) => d !== null && Number.isInteger(d) && d > 1900 && d < 2100);
  if (!years && !before.every((c) => formatKind(codeOf(model, c)) === "date")) return false;
  const steps = days.slice(1).map((d, k) => ((days[k] ?? Number.NaN) - (d ?? Number.NaN)) / (k === 0 ? gap : 1));
  const [step = Number.NaN] = steps;
  return step > 0 && steps.every((s) => Math.abs(s - step) <= (step > UNEVEN * 2 ? UNEVEN : 0));
}

/** Whether two headings name times in one form. */
const isAlike = (a: CellModel | undefined, b: CellModel): boolean => a !== undefined && isFilled(a) && shapeOf(a) === shapeOf(b) && (valueOf(a) === null) === (valueOf(b) === null);

interface Plain {
  readonly cell: CellModel;
  readonly beside: CellModel;
  /** What it shows, and would show in the format of those beside it; null where the file does not hold its value. */
  readonly shows: readonly [is: string, would: string] | null;
}

/** A figure in another number format than the one its neighbours share. */
function plainAt(model: WorkbookModel, cell: CellModel, before: readonly CellModel[]): Plain[] {
  const [beside] = before;
  const [code, ...others] = new Set(before.map((c) => codeOf(model, c)));
  if (beside === undefined || code === undefined || others.length > 0 || plain(code) || codeOf(model, cell) === code) return [];
  if (valueOf(cell) === null) return cell.formula !== null && cell.cached === null && plain(codeOf(model, cell)) ? [{ cell, beside, shows: null }] : [];
  const [is = "", would = ""] = [cell, { ...cell, xf: beside.xf }].map((c) => shownText(c, model).shown);
  return is === would ? [] : [{ cell, beside, shows: [is, would] }];
}

export interface Next {
  /** The columns before it whose headings go on in one form, up to the last that was there. */
  readonly first: number;
  readonly last: number;
  readonly heading: CellModel;
  /** The cells that lack the form of the columns before it. */
  readonly plain: readonly Plain[];
}

/** The columns with nothing in them before whose heading goes on from the columns before them. */
function nextOn(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): Map<number, Next> {
  const cols = colsNow(old, sheet, rowsNow(old, sheet)).now;
  const colsWith = (s: SheetModel): Set<number> => new Set(s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter(isFilled).map((c) => c.at.col)));
  const stood = new Set([...colsWith(old)].flatMap((c) => cols.get(c) ?? []));
  const found = new Map<number, Next>();
  for (const col of [...colsWith(sheet)].filter((c) => !stood.has(c)).toSorted((a, b) => a - b)) {
    let last = col - 1;
    while (last > 0 && !stood.has(last) && found.has(last)) last--;
    const near = Array.from({ length: BEFORE }, (_, k) => last - k);
    if (!near.every((c) => stood.has(c))) continue;
    const rows = sheet.cells.rowNumbers().flatMap((row) => {
      const [cell, before] = [sheet.cells.get(row, col), near.flatMap((c) => sheet.cells.get(row, c) ?? []).filter(isFilled)];
      return cell === undefined || !isFilled(cell) || before.length < BEFORE ? [] : [{ cell, before }];
    });
    const from = rows.findIndex(({ cell, before }) => goesOn(now, cell, before, col - last));
    const heading = rows[from]?.cell;
    if (heading === undefined) continue;
    let first = last - BEFORE + 1;
    while (isAlike(sheet.cells.get(heading.at.row, first - 1), heading)) first--;
    found.set(col, { first, last, heading, plain: rows.slice(from).flatMap(({ cell, before }) => plainAt(now, cell, before)) });
  }
  return found;
}

// Several finders ask of one check.
const known = new WeakMap<BookLook, ReadonlyMap<SheetModel, ReadonlyMap<number, Next>>>();

/** Those of each sheet that was there; none where no old file is known. */
export function nextCols(look: BookLook): ReadonlyMap<SheetModel, ReadonlyMap<number, Next>> {
  const { was, now } = look;
  if (was === null) return new Map();
  const pairs = [...sheetsNow(was.model, now.model)].filter(([, sheet]) => sheet.kind === "worksheet");
  const found = known.get(look) ?? new Map(pairs.map(([old, sheet]) => [sheet, nextOn(was.model, old, now.model, sheet)] as const));
  known.set(look, found);
  return found;
}

export const nextKey = (sheet: string, col: number): string => `nextperiod ${sheet} ${col}`;

function finding(model: WorkbookModel, sheet: SheetModel, col: number, cells: readonly Plain[]): Finding[] {
  const [first] = cells;
  if (first === undefined) return [];
  const quoted = cells.flatMap(({ cell, beside, shows }) => (shows === null ? [] : [{ cell, beside, shows }]));
  const said = quoted.slice(0, QUOTED).map(({ cell, beside, shows }) => `${at(cell)} shows "${shows[0]}" and would show "${shows[1]}" as ${at(beside)} does`);
  const beside = columnLetters(first.beside.at.col);
  return [
    {
      key: nextKey(sheet.name, col),
      at: `sheet "${sheet.name}", column ${columnLetters(col)}`,
      seen: `goes on from column ${beside} without its number format in ${cells.length === 1 ? "one cell" : `${cells.length} cells`}: ${said.length === 0 ? `${at(first.cell)} has none, and ${at(first.beside)} has \`${codeOf(model, first.beside)}\`` : said.join(", ")}`,
      fix: `Give each cell of ${columnLetters(col)} the look of the one beside it in ${beside} (openpyxl: new._style = copy(old._style))`,
      rank: 2,
    },
  ];
}

export const nextPeriods = (look: BookLook): Finding[] =>
  [...nextCols(look)].flatMap(([sheet, next]) => [...next].flatMap(([col, { plain }]) => finding(look.now.model, sheet, col, plain)));
