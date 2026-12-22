// Words among the figures a chart reads, a logger's "ERR" or the empty text a formula gives. Excel draws a cell with a
// text as 0, where it draws nothing for an empty one, so a line falls to the floor of its chart; a scatter with one word
// among its X values stands at 1, 2, 3 and so on. LibreOffice 24.2 draws the 0 in a line chart alone, and only where the
// chart does not join its empty cells by a line, so a drawing by it may show none of it.
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, ChartModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, parseA1, quoteSheet, type Area } from "@agentic-office/types";
import { areasOf } from "./areas.ts";

/** Places and words named; past this many the rest are counted. */
const NAMED = 3;
/** Signs of a word shown. */
const LONG = 20;
/** A figure typed as a text: "310 t", "£1,200". */
const FIGURE = /^(?:[A-Z]{3} ?|[^\p{L}\d<>~]{1,3})?\d/u;

type Draws = "line" | "area" | "bars" | "x";

export interface ChartTexts {
  readonly sheet: SheetModel;
  readonly chart: ChartModel;
  /** What the words do to: a line, one that is stacked or an area, the 0 written on a bar, the X values of a scatter. */
  readonly draws: Draws;
  /** The cells, all on one sheet, and whether the chart reads them down a column. */
  readonly on: SheetModel;
  readonly words: readonly Word[];
  readonly down: boolean;
}

interface Word {
  readonly cell: CellModel;
  readonly text: string;
}

/** What a formula comes to; null where it is not known. */
type ValueOf = (c: CellModel) => CellValue | null;

const stored: ValueOf = (c) => c.cached;

interface Read {
  readonly on: SheetModel;
  readonly down: boolean;
  readonly numbers: number;
  readonly words: readonly Word[];
}

/** The cells a chart reads by `ref` and draws: none that stands hidden. */
function cellsBy(model: WorkbookModel, ref: string | null): { readonly on: SheetModel; readonly range: Area; readonly cells: readonly CellModel[] } | null {
  const p = ref === null ? null : parseA1(ref);
  const on = p?.ok === true ? model.sheets.find((s) => s.name.toLowerCase() === p.sheet?.toLowerCase()) : undefined;
  if (p?.ok !== true || on === undefined) return null;
  const { top, bottom, left, right } = p.range;
  const shown = (c: CellModel): boolean => c.at.col >= left && c.at.col <= right && on.rows.get(c.at.row)?.hidden !== true && on.cols.get(c.at.col)?.hidden !== true;
  return { on, range: p.range, cells: on.cells.rowNumbers().flatMap((r) => (r >= top && r <= bottom ? on.cells.row(r).filter(shown) : [])) };
}

/** What they give it, less headings. */
function readBy(model: WorkbookModel, ref: string | null, valueOf: ValueOf): Read | null {
  const read = cellsBy(model, ref);
  if (read === null) return null;
  const { on, cells, range: { top, left, right } } = read;
  // A word with nothing before it is the heading of what follows, no reading that failed: emptying it would take the
  // heading of a table, and the check of what a chart reads names those in a first cell.
  const heads = (c: CellModel): boolean => c.formula === null && !isFilled(left === right ? on.cells.get(c.at.row - 1, left) : on.cells.get(top, c.at.col - 1));
  const values = cells.map((cell) => ({ cell, is: cell.formula === null ? cell.input : valueOf(cell) }));
  const words = values.flatMap(({ cell, is }): Word[] => (is?.kind === "text" && !heads(cell) ? [{ cell, text: is.s }] : []));
  return { on, down: left === right, numbers: values.filter(({ is }) => is?.kind === "number").length, words };
}

/** What each series of the chart is drawn as; null for one a 0 does not show in, or whose kind is not known. */
function drawnAs(chart: ChartModel, i: number): Draws | null {
  const { kind, plots, stack } = chart;
  const as = chart.places?.[i]?.as ?? (plots.length === 1 ? kind : null);
  if (as === "scatter") return "line";
  if (as === "line") return stack === null ? "line" : "area";
  if (as === "area") return "area";
  return (as === "column" || as === "bar") && chart.looks[i]?.labels === true ? "bars" : null;
}

function textsIn(model: WorkbookModel, sheet: SheetModel, chart: ChartModel, valueOf: ValueOf): ChartTexts[] {
  const found = chart.series.flatMap((s, i): (Read & { readonly draws: Draws })[] => {
    const draws = drawnAs(chart, i);
    const values = draws === null ? null : readBy(model, s.values, valueOf);
    const x = chart.kind === "scatter" ? readBy(model, s.categories, valueOf) : null;
    return [
      ...(draws === null || values === null || values.numbers === 0 || values.words.length === 0 ? [] : [{ ...values, draws }]),
      ...(x === null || x.words.length === 0 || x.numbers <= x.words.length ? [] : [{ ...x, draws: "x" as const }]),
    ];
  });
  return [...Map.groupBy(found, (f) => `${f.draws} ${String(f.on.key)} ${f.down}`).values()].flatMap(([first, ...more]) =>
    first === undefined ? [] : [{ sheet, chart, draws: first.draws, on: first.on, down: first.down, words: [...new Map([first, ...more].flatMap((f) => f.words).map((w) => [w.cell, w] as const)).values()] }],
  );
}

const shownCharts = (model: WorkbookModel): { readonly sheet: SheetModel; readonly chart: ChartModel }[] =>
  model.sheets.flatMap((sheet) => (sheet.state === "visible" ? sheet.charts.map((chart) => ({ sheet, chart })) : []));
const allIn = (model: WorkbookModel, valueOf: ValueOf): ChartTexts[] => shownCharts(model).flatMap(({ sheet, chart }) => textsIn(model, sheet, chart, valueOf));

/** Whether a chart that words would harm reads a formula whose value the file does not hold. */
export const readsUnvalued = (model: WorkbookModel): boolean =>
  shownCharts(model).some(({ chart }) =>
    chart.series.some((s, i) => {
      const read = [...(drawnAs(chart, i) === null ? [] : [s.values]), ...(chart.kind === "scatter" ? [s.categories] : [])];
      return read.some((ref) => cellsBy(model, ref)?.cells.some((c) => c.formula !== null && c.cached === null) === true);
    }),
  );

/** Whether a chart of the old workbook is this one: by its title, or by the cells it draws. */
const sameChart = (a: ChartModel, b: ChartModel): boolean =>
  (a.title !== null && a.title === b.title) || a.series.map((s) => s.values).join() === b.series.map((s) => s.values).join();

/**
 * The charts that read words among their figures and read none before, or fewer. `before`: null where it is not known.
 * `worked`: what the formulas of `after` come to that hold no value; the same formula with none came to it before too.
 */
export function chartTextsNew(before: WorkbookModel | null, after: WorkbookModel, worked: ReadonlyMap<CellModel, CellValue> = new Map()): ChartTexts[] {
  const now = allIn(after, (c) => c.cached ?? worked.get(c) ?? null);
  if (before === null || now.length === 0) return now;
  const names = new Map(before.sheets.map((s) => [s.key, s.name] as const));
  const had = allIn(before, (c) => {
    const twin = after.sheets.find((s) => s.name === names.get(c.at.sheet))?.cells.get(c.at.row, c.at.col);
    return c.cached ?? (twin?.formula?.stored === c.formula?.stored && twin !== undefined ? (worked.get(twin) ?? null) : null);
  });
  return now.filter((x) => !had.some((o) => o.draws === x.draws && o.words.length >= x.words.length && sameChart(o.chart, x.chart)));
}

/** The same chart's words as they stand in a workbook now, by its number; null for none. */
export const chartTextsAt = (model: WorkbookModel, sheet: SheetModel, n: number, draws: string): ChartTexts | null =>
  sheet.charts.filter((c) => c.n === n).flatMap((c) => textsIn(model, sheet, c, stored)).find((x) => x.draws === draws) ?? null;

const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const some = (xs: readonly string[]): string => (xs.length > NAMED ? `${xs.slice(0, NAMED).join(", ")} and ${xs.length - NAMED} more` : listed(xs));
const short = (t: string): string => `"${t.length > LONG ? `${t.slice(0, LONG).trimEnd()}…` : t}"`;

/** What a person sees of it in Excel, and what to write. */
export function chartTextsSaid({ draws, on, words, down }: ChartTexts): { readonly seen: string; readonly how: string } {
  const cells = words.map((w) => w.cell);
  const first = formatA1({ top: cells[0]?.at.row ?? 1, bottom: cells[0]?.at.row ?? 1, left: cells[0]?.at.col ?? 1, right: cells[0]?.at.col ?? 1 }, null);
  const one = cells.length === 1;
  const texts = [...new Set(words.map((w) => w.text.trim()))];
  const typed = cells.every((c) => c.formula === null);
  const at = `${quoteSheet(on.name)}!${some(areasOf(cells.map((c) => c.at)).map((a) => formatA1(a, null)))}`;
  const none = texts.length === 1 && texts[0] === "";
  const hold = none ? `${one ? "holds" : "hold"} an empty text` : `${one ? "holds a word" : "hold words"} (${some(texts.map(short))})`;
  const figures = texts.every((x) => FIGURE.test(x));
  const seen = {
    line: `its line falls to 0 at ${at}, which ${hold}: Excel draws a text as 0`,
    area: `it falls to 0 at ${at}, which ${hold}: Excel draws a text as 0`,
    bars: `it writes a 0 for ${at}, which ${hold}: Excel draws a text as 0`,
    x: `${at} ${hold} among its X values, and Excel then sets every point at 1, 2, 3 and so on`,
  }[draws];
  const helper = `\`=IF(ISNUMBER(${first}),${first},NA())\` and so on ${down ? "down" : "across"}`;
  const empty = typed ? `, or empty ${one ? "that cell if its word says" : "those cells if their words say"} nothing` : "";
  if (typed && figures) return { seen, how: `store ${one ? "it as a number" : "them as numbers"}, the unit in the heading or the number format` };
  const how = {
    line: `let it read a helper ${down ? "column" : "row"}, ${helper}, as Excel draws no point for #N/A${empty}`,
    area: `draw it as a line that is not stacked, from a helper ${down ? "column" : "row"}, ${helper}: an area or a stack falls to 0 at an empty cell too`,
    bars: `${typed ? `empty ${one ? "that cell" : "those cells"}, or ` : ""}give its data labels a number format that shows no 0, as \`#,##0;-#,##0;\``,
    x: `let it read its X values from a helper ${down ? "column" : "row"}, ${helper}${empty}`,
  }[draws];
  return { seen, how };
}
