// What a new or changed chart reads from the workbook: each range's reference, the texts its cells show, the numbers
// they hold with the number format an axis linked to its source shows, and its series' names and values.
import {
  columnLetters,
  parseA1,
  quoteSheet,
  type Area,
  type ChartKind,
  type ChartSeriesIn,
  type RangeAt,
} from "@agentic-office/types";
import type { NewCategories, NewPoints, NewSeries } from "../charts/index.ts";
import { valueOf } from "../regions/grid.ts";
import { shownText } from "../regions/shown.ts";
import { showsHours, type CellModel, type WorkbookModel } from "../sml/index.ts";
import { sheetOf } from "./context.ts";

export const absolute = (a: Area): string => {
  const c = (row: number, col: number) => `$${columnLetters(col)}$${row}`;
  const first = c(a.top, a.left);
  return a.top === a.bottom && a.left === a.right ? first : `${first}:${c(a.bottom, a.right)}`;
};

export function refOf(model: WorkbookModel, r: RangeAt): string {
  return `${quoteSheet(sheetOf(model, r.sheet)?.name ?? "")}!${absolute(r)}`;
}

function cellsOf(model: WorkbookModel, r: RangeAt): (CellModel | undefined)[] {
  const sheet = sheetOf(model, r.sheet);
  const out: (CellModel | undefined)[] = [];
  for (let row = r.top; row <= r.bottom; row++)
    for (let col = r.left; col <= r.right; col++) out.push(sheet?.cells.get(row, col));
  return out;
}

const textsOf = (model: WorkbookModel, r: RangeAt): NewPoints<string> => ({
  ref: refOf(model, r),
  points: cellsOf(model, r).map((c) => (c === undefined ? "" : shownText(c, model).shown)),
});
/**
 * The cells' values, with the number format of the first that holds a number, or a formula the batch has not worked
 * out yet, which a linked axis shows: a formula's cell has its format before its value.
 */
export function numbersOf(model: WorkbookModel, r: RangeAt): NewPoints<number | null> {
  const cells = cellsOf(model, r);
  const points = cells.map(numberIn);
  const first = cells.find((c, i) => points[i] !== null || unworked(c));
  const code = first === undefined ? undefined : model.styles.classOf(first.xf)?.numberFormat.code;
  return { ref: refOf(model, r), points, ...(code === undefined ? {} : { formatCode: code }) };
}

function numberIn(c: CellModel | undefined): number | null {
  const v = c === undefined ? null : valueOf(c);
  return v?.kind === "number" ? v.n : null;
}

/** A formula the batch has not worked out yet: written in it, its value comes once the batch is applied. */
const unworked = (c: CellModel | undefined): boolean =>
  c?.input.kind === "formula" && c.cached === null;

/** Whether the cells hold a number, or a formula the batch has not worked out yet, which is taken to give one. */
export const holdsNumbers = (model: WorkbookModel, r: RangeAt): boolean =>
  cellsOf(model, r).some((c) => numberIn(c) !== null || unworked(c));

/**
 * What the series are drawn against: the cells' texts, or a scatter's x values as numbers; each with the number format
 * of the first cell that holds a number, which an axis linked to its source shows (a date's code, so a viewer that
 * reads the cells draws the dates, not their serials).
 */
export function categoriesOf(model: WorkbookModel, kind: ChartKind, r: RangeAt): NewCategories {
  const numbers = numbersOf(model, r);
  if (kind === "scatter") return numbers;
  const code = numbers.formatCode;
  return {
    ...textsOf(model, r),
    ...(code === undefined ? {} : { formatCode: code }),
    ...(holdHours(model, r, numbers) ? { hours: true } : {}),
  };
}

/** Whether the cells hold a part of a day, or formulas not worked out yet in a format that shows one. */
function holdHours(model: WorkbookModel, r: RangeAt, n: NewPoints<number | null>): boolean {
  if (n.points.some((p) => p !== null && !Number.isInteger(p))) return true;
  return showsHours(n.formatCode ?? "General") && cellsOf(model, r).some(unworked);
}

export function seriesOf(model: WorkbookModel, s: ChartSeriesIn): NewSeries {
  if (s.name === undefined) return { name: null, values: numbersOf(model, s.values) };
  if ("text" in s.name)
    return { name: { ref: null, text: s.name.text }, values: numbersOf(model, s.values) };
  const { sheet, row, col } = s.name;
  const cell = textsOf(model, { sheet, top: row, left: col, bottom: row, right: col });
  return {
    name: { ref: cell.ref, text: cell.points[0] ?? "" },
    values: numbersOf(model, s.values),
  };
}

/** A chart's stored reference as a range of the model, as a new series' categories take it. */
export function rangeOfRef(model: WorkbookModel, ref: string | null): RangeAt | null {
  const p = ref === null ? null : parseA1(ref);
  if (p === null || !p.ok || p.sheet === null) return null;
  const name = p.sheet.toLowerCase();
  const sheet = model.sheets.find((s) => s.name.toLowerCase() === name);
  return sheet === undefined ? null : { sheet: sheet.key, ...p.range };
}
