// The fact line of a column whose formula is not one down the rows its header heads: `# the formula changes down
// column F: =B4*D4 in rows 4 to 7, =B10*D10*(1+$B$1) in rows 10 to 13`. The rows are the block's and those under it, up
// to the next block, that fill its columns. A formula over other rows of its own column, as a subtotal, is none of the
// column's. Another formula counts over two rows or more where it reads a cell the column's most used one does; one row
// alone counts where the rows either side of it hold one formula, or where nearly all the column's do, and the first
// row of a column that carries the row above on is its start. It is a fact, not a fault: a column may well change its
// formula where its rows change their kind.
import { columnLetters, type Area } from "@agentic-office/types";
import type { FormulaForm } from "../../core/formula/index.ts";
import { formsDown, type CellModel, type FormDown, type SheetModel } from "../../core/sml/index.ts";
import { filled, runsIn, type Block } from "./blocks.ts";
import { escaped } from "./text.ts";

/** One formula of a column: its relative form, its text at its first row, and the runs of rows that hold it. */
interface Form {
  readonly relative: string;
  readonly text: string;
  readonly rows: number;
  readonly runs: readonly (readonly [number, number])[];
}

/** Formulas named in one line, and runs of rows named for each; past these the rest are counted. */
const FORMS = 4;
const RUNS = 3;
/** Lines for one block; past this many the columns left are counted. */
const LINES = 8;
/** A formula's text in the line. */
const LENGTH = 120;
/** The share of a column's formulas that makes them one form a lone row departs from. */
const SHARE = 0.8;

export const FORMS_LINE: RegExp = /^# the formula changes down columns? [A-Z]+\b/u;

/** The rows under `b`, of those laid out after it, that fill at least half the columns most of its own rows fill. */
function rowsUnder(sheet: SheetModel, b: Block, after: readonly number[]): number[] {
  if (after.length === 0) return [];
  const count = new Map<number, number>();
  const own = rowsFrom(b.data.first, b.data.last).map((row) => colsOf(sheet, row)).filter((cols) => cols.length > 1);
  for (const col of own.flat()) count.set(col, (count.get(col) ?? 0) + 1);
  const usual = new Set([...count].filter(([, n]) => n * 2 >= own.length).map(([col]) => col));
  return after.filter((row) => {
    const cols = colsOf(sheet, row);
    const inside = cols.every((col) => col >= b.left && col <= b.right);
    return inside && cols.length > 1 && cols.filter((col) => usual.has(col)).length * 2 >= usual.size;
  });
}

const rowsFrom = (a: number, z: number): number[] => Array.from({ length: Math.max(0, z - a + 1) }, (_, k) => a + k);
const colsOf = (sheet: SheetModel, row: number): number[] => sheet.cells.row(row).filter(filled).map((c) => c.at.col);

/** Whether the formula reads its own column in a row other than the one right above, as a total of its rows does. */
const overOwn = (c: CellModel, isTold: (r: Area) => boolean = (r) => r.top !== c.at.row - 1 || r.bottom !== c.at.row - 1): boolean =>
  c.formula?.refs.some(
    (r) =>
      (r.kind === "cell" || r.kind === "range") &&
      (r.sheet === null || r.sheet === c.at.sheet) &&
      r.range.left <= c.at.col &&
      r.range.right >= c.at.col &&
      isTold(r.range),
  ) === true;

/** The cells a relative form reads, each once: `RC[-4]`, `R1C2`. */
const reads = (relative: string): Set<string> => new Set(relative.match(/R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?/gu) ?? []);

/** The rows of a block's data, and those under it that its header heads. */
interface Rows {
  readonly data: { readonly first: number; readonly last: number };
  readonly under: readonly number[];
}

/** The column's formulas over `rows`, in the order of their first rows. */
function formsOf(sheet: SheetModel, col: number, { data, under }: Rows): Form[] {
  const found = new Map<string, { readonly first: CellModel; readonly rows: number[] }>();
  /** The forms of the column that name no cell of it, wherever they stand in it. */
  const beside = new Map<FormulaForm, boolean>();
  const isBeside = (f: FormDown): boolean => {
    const known = f.form === null ? undefined : beside.get(f.form);
    if (known !== undefined) return known;
    const c = f.cell();
    const is = c.formula !== null && !overOwn(c, () => true);
    if (f.form !== null) beside.set(f.form, is);
    return is;
  };
  const put = (f: FormDown): void => {
    if (f.form === null ? isLeftOut(f.cell()) : !f.form.parsed || (!isBeside(f) && overOwn(f.cell()))) return;
    const relative = f.form?.relative ?? f.cell().formula?.relative ?? "";
    const held = found.get(relative);
    if (held === undefined) found.set(relative, { first: f.cell(), rows: [f.row] });
    else held.rows.push(f.row);
  };
  formsDown(sheet.cells, col, data.first, data.last, put);
  for (const row of under) formsDown(sheet.cells, col, row, row, put);
  return [...found].map(([relative, { first, rows }]) => {
    const text = escaped(first.input.kind === "formula" ? first.input.text : "");
    return {
      relative,
      text: text.length > LENGTH ? `${text.slice(0, LENGTH - 1)}…` : text,
      rows: rows.length,
      runs: runsIn(rows),
    };
  });
}

/** A formula of several cells is one of the column's by its own cell alone. */
const isLeftOut = (c: CellModel): boolean => c.role !== "own" || c.formula === null || !c.formula.parsed || overOwn(c);

/** The column's formulas where they change down its rows; none for a column of one. */
function apart(sheet: SheetModel, col: number, rows: Rows): Form[] {
  const all = formsOf(sheet, col, rows);
  const [main] = all.toSorted((a, b) => b.rows - a.rows);
  if (main === undefined || all.length < 2 || main.rows < 2) return [];
  const held = all.reduce((n, f) => n + f.rows, 0);
  const inMain = (row: number): boolean => main.runs.some(([a, z]) => row >= a && row <= z);
  const cells = reads(main.relative);
  const alike = (f: Form): boolean => [...reads(f.relative)].some((r) => cells.has(r));
  const starts = (row: number): boolean => main.relative.includes("R[-1]C") && inMain(row + 1) && !inMain(row - 1);
  const lone = (row: number): boolean =>
    !starts(row) && ((inMain(row - 1) && inMain(row + 1)) || main.rows >= SHARE * held);
  const others = all.filter((f) => f !== main && f.runs.some(([a, z]) => (z > a ? alike(f) : lone(a))));
  return others.length === 0 ? [] : all.filter((f) => f === main || others.includes(f) || alike(f));
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** "rows 4 to 7 and 10 to 13", "row 9", "rows 4 to 7, 10 to 13, 16 to 19 and 5 more runs down to 62". */
function rowsText(f: Form): string {
  const [[first, last] = [0, 0]] = f.runs;
  if (f.runs.length === 1 && first === last) return `row ${first}`;
  const named = f.runs.slice(0, RUNS).map(([a, z]) => (a === z ? String(a) : `${a} to ${z}`));
  const more = f.runs.length - named.length;
  const end = f.runs.at(-1)?.[1] ?? last;
  return `rows ${more === 0 ? listed(named) : `${named.join(", ")} and ${more} more ${more === 1 ? "run" : "runs"} down to ${end}`}`;
}

/** "column F", "columns F and G", "columns C to M and P". */
const colsText = (cols: readonly number[]): string =>
  `${cols.length === 1 ? "column" : "columns"} ${listed(
    runsIn(cols).flatMap(([a, z]) =>
      z - a > 1 ? [`${columnLetters(a)} to ${columnLetters(z)}`] : rowsFrom(a, z).map(columnLetters),
    ),
  )}`;

function lineOf(cols: readonly number[], forms: readonly Form[]): string {
  const named = forms.slice(0, FORMS).map((f) => `${f.text} in ${rowsText(f)}`);
  const more = forms.length > FORMS ? `, and ${forms.length - FORMS} more` : "";
  const whose = cols.length === 1 ? "" : `, in ${columnLetters(cols[0] ?? 1)}`;
  return `# the formula changes down ${colsText(cols)}${whose}: ${named.join(", ")}${more}`;
}

/**
 * The fact lines of the block's columns whose formula changes down their rows; columns whose formulas are the same
 * moved along share one. `after` is the rows laid out between the block and the next.
 */
export function formLines(sheet: SheetModel, b: Block, after: readonly number[]): string[] {
  if (b.header === null) return [];
  const rows = { data: b.data, under: rowsUnder(sheet, b, after) };
  const alike = new Map<string, { readonly cols: number[]; readonly forms: readonly Form[] }>();
  for (const col of rowsFrom(b.left, b.right)) {
    const forms = apart(sheet, col, rows);
    if (forms.length === 0) continue;
    const key = JSON.stringify(forms.map((f) => [f.relative, f.runs]));
    const held = alike.get(key);
    if (held === undefined) alike.set(key, { cols: [col], forms });
    else held.cols.push(col);
  }
  const lines = [...alike.values()].map((x) => lineOf(x.cols, x.forms));
  const left = [...alike.values()].slice(LINES).flatMap((x) => x.cols);
  return left.length === 0
    ? lines
    : [...lines.slice(0, LINES), `# the formula changes down ${colsText(left)} too`];
}
