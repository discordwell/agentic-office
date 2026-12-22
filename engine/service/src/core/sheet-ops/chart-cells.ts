// The cells a chart's ranges mean, for a chart a save adds or whose series it changes. A whole column, B:B, is the rows
// of the list in it, without its heading and its total; a heading in the first cell of a series' range is the series'
// name, and no point of its own, as an application takes a selection with its headings; and a name that is the address
// of a cell past all the sheet holds is a word, Q1. Everything else is as it was typed.
import { columnLetters, type Area, type ChartSeriesIn, type RangeAt } from "@agentic-office/types";
import { regionsOf, valueOf } from "../regions/index.ts";
import { shownText } from "../regions/shown.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { holdsNumbers } from "./chart-points.ts";
import { sheetOf } from "./context.ts";

export interface ChartCells {
  readonly series: readonly ChartSeriesIn[];
  readonly categories: RangeAt | null;
  /** What of the ranges is not drawn as typed: the rest of whole columns, a heading; [] where all of them is. */
  readonly read: readonly ("whole" | "heading")[];
}

const LAST_ROW = 1_048_576;
const LAST_COL = 16_384;

const wholeCols = (r: RangeAt): boolean => r.top === 1 && r.bottom === LAST_ROW;
const wholeRows = (r: RangeAt): boolean => r.left === 1 && r.right === LAST_COL;
const whole = (r: RangeAt | null): boolean => r !== null && (wholeCols(r) || wholeRows(r));

/** The list a whole column stands in. */
const listIn = (model: WorkbookModel, sheet: SheetModel, r: RangeAt) =>
  regionsOf(sheet, model).find((x) => x.source !== "form" && x.range.left <= r.left && r.left <= x.range.right);

/** The first and last line of the list in a whole column or row: its data rows where it is a list's, else its numbers. */
function linesIn(model: WorkbookModel, sheet: SheetModel, r: RangeAt): readonly [number, number] | null {
  const down = wholeCols(r);
  const region = down ? listIn(model, sheet, r) : undefined;
  if (region !== undefined) return [region.data.first, region.data.last];
  const used = sheet.used;
  if (used === null) return null;
  let span: [number, number] | null = null;
  const [from, to] = down ? [used.top, used.bottom] : [used.left, used.right];
  for (let k = from; k <= to; k++) {
    const c = down ? sheet.cells.get(k, r.left) : sheet.cells.get(r.top, k);
    if (c === undefined || valueOf(c)?.kind !== "number") continue;
    span = span === null ? [k, k] : [span[0], k];
  }
  return span;
}

const cut = (r: RangeAt, [first, last]: readonly [number, number]): RangeAt =>
  wholeCols(r) ? { ...r, top: first, bottom: last } : { ...r, left: first, right: last };

/** A series of a whole column by the heading of the list in it, where it has no name of its own. */
function namedByList(model: WorkbookModel, s: ChartSeriesIn): Pick<ChartSeriesIn, "name"> {
  const sheet = sheetOf(model, s.values.sheet);
  const row = s.name !== undefined || sheet === undefined || !wholeCols(s.values) ? null : (listIn(model, sheet, s.values)?.headerRow ?? null);
  return row === null ? {} : { name: { sheet: s.values.sheet, row, col: s.values.left } };
}

/** Whole columns and rows cut to the lines of the list in them, one list's for all. */
export function wholeCut(model: WorkbookModel, c: Omit<ChartCells, "read">): Omit<ChartCells, "read"> | null {
  const all = c.series.map((s) => s.values);
  const [one, bounded] = [all.find(whole), all.find((r) => !whole(r))];
  if (one === undefined && !whole(c.categories)) return null;
  const like = one ?? c.categories;
  const sheet = like === null ? undefined : sheetOf(model, like.sheet);
  if (like === null || sheet === undefined) return null;
  const other = bounded ?? (whole(c.categories) ? undefined : (c.categories ?? undefined));
  const beside: readonly [number, number] | null =
    other === undefined ? null : wholeCols(like) ? [other.top, other.bottom] : [other.left, other.right];
  const lines = beside ?? linesIn(model, sheet, like);
  if (lines === null) return null;
  return {
    series: c.series.map((s) => (whole(s.values) ? { ...s, ...namedByList(model, s), values: cut(s.values, lines) } : s)),
    categories: c.categories !== null && whole(c.categories) ? cut(c.categories, lines) : c.categories,
  };
}

/** Words that stand for a missing value, which head nothing. */
const NO_VALUE = /^(?:n\/?a|na|nil|none|null|tbc|tbd|unknown|missing|closed|no data)\.?$/iu;
const textIn = (model: WorkbookModel, c: CellModel | undefined): string | null =>
  c === undefined || valueOf(c)?.kind !== "text" ? null : shownText(c, model).shown.trim();
const heads = (s: string | null): s is string => s !== null && /\p{L}/u.test(s) && !NO_VALUE.test(s);

const upright = (r: Area): boolean => r.left === r.right && r.bottom > r.top;
const level = (r: Area): boolean => r.top === r.bottom && r.right > r.left;
const count = (r: Area): number => (r.bottom - r.top + 1) * (r.right - r.left + 1);
const past = (r: RangeAt): RangeAt => (upright(r) ? { ...r, top: r.top + 1 } : { ...r, left: r.left + 1 });

/** Whether the first cell of a series' range is a heading over the numbers in the rest of it. */
function headed(model: WorkbookModel, r: RangeAt): boolean {
  const sheet = sheetOf(model, r.sheet);
  if (sheet === undefined || !(upright(r) || level(r))) return false;
  if (!heads(textIn(model, sheet.cells.get(r.top, r.left))) || !holdsNumbers(model, past(r))) return false;
  if (level(r) || regionsOf(sheet, model).some((x) => x.headerRow === r.top && x.range.left <= r.left && r.left <= x.range.right)) return true;
  // Words right above it are the heading then, and the text in the range is a point with no value.
  return r.top === 1 || !heads(textIn(model, sheet.cells.get(r.top - 1, r.left)));
}

/** A name that is the address of a cell past all its sheet holds, as the word it is. */
function worded(model: WorkbookModel, s: ChartSeriesIn): ChartSeriesIn {
  if (s.name === undefined || "text" in s.name) return s;
  const { row, col } = s.name;
  const used = sheetOf(model, s.name.sheet)?.used ?? null;
  const past = used !== null && (row > used.bottom || col > used.right);
  return past ? { ...s, name: { text: `${columnLetters(col)}${row}` } } : s;
}

export function cellsMeant(
  model: WorkbookModel,
  series: readonly ChartSeriesIn[],
  categories: RangeAt | null,
): ChartCells {
  const named = { series: series.map((s) => worded(model, s)), categories };
  const bounded = wholeCut(model, named);
  const c = bounded ?? named;
  const read = bounded === null ? [] : (["whole"] as const);
  const [first] = c.series;
  if (first === undefined || !c.series.every((s) => headed(model, s.values))) return { ...c, read };
  const along = c.categories !== null && count(c.categories) === count(first.values);
  return {
    series: c.series.map((s) => {
      const { sheet, top, left } = s.values;
      return { values: past(s.values), name: s.name ?? { sheet, row: top, col: left } };
    }),
    categories: along && c.categories !== null ? past(c.categories) : c.categories,
    read: [...read, "heading"],
  };
}
