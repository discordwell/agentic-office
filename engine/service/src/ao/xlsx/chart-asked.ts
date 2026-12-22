// The cells a chart's line names, held against the lists of its sheet: a series or categories given by a column's heading
// are that column's cells, and a line that names no cells to draw is refused with the whole line to write, in the words
// typed and this sheet's own cells.
import { parseA1 } from "@agentic-office/types";
import { unquoted } from "../chart-settings.ts";
import { isRange } from "./chart-ranges.ts";
import type { ChartColumn, ChartTable } from "./chart-tables.ts";
import { chartText, type ChartParts, type ChartSeries } from "./charts.ts";

const folded = (s: string): string => (unquoted(s) ?? "").trim().toLowerCase();
const isAddress = (s: string): boolean => isRange(s) || parseA1(s).ok;

/** The one column of the sheet's lists under this heading; null with none or several. */
function columnNamed(tables: readonly ChartTable[], words: string): ChartColumn | null {
  const found = tables.flatMap((t) => t.columns).filter((c) => c.name !== null && folded(c.name.text) === folded(words));
  return found.length === 1 ? (found[0] ?? null) : null;
}

/** A range written with a dash or `to`, `B3-B6`, as an address. */
const colon = (s: string): string => s.replace(/^([^ ]*\$?[A-Z]{1,3}\$?\d+)(?: ?[-–—] ?| to |\.\.)(\$?[A-Z]{1,3}\$?\d+)$/u, "$1:$2");

/** A series' name: a cell's address, or words, which a line may give without quotes. */
const nameOf = (s: string | null): string | null => (s === null || s.startsWith('"') || isAddress(s) ? s : `"${s}"`);

/** The parts with each range in the folder's form, each column named by its heading as its cells, and words as a name. */
function cellsNamed(typed: ChartParts, tables: readonly ChartTable[]): ChartParts {
  const p = {
    ...typed,
    categories: typed.categories === null ? null : colon(typed.categories),
    series: typed.series.map((s) => ({ ...s, values: colon(s.values), name: nameOf(s.name) })),
  };
  const across = p.categories === null || isAddress(p.categories) ? null : columnNamed(tables, p.categories);
  const series = p.series.map((s): ChartSeries => {
    const c = isAddress(s.values) ? null : columnNamed(tables, s.values);
    return c === null ? s : { ...s, values: c.values, name: s.name ?? c.name?.cell ?? null };
  });
  return { ...p, categories: across?.values ?? p.categories, series };
}

/** Cells of the sheet for a chart of `p`: along the first column of a list, the one its title speaks of or the first of numbers. */
function cellsFor(p: ChartParts, tables: readonly ChartTable[]): Pick<ChartParts, "categories" | "series"> {
  const said = [p.title, p.axes?.values, p.alt].join(" ").toLowerCase();
  const table = tables.find((t) => t.columns.some((c) => c.values === p.categories)) ?? tables.find((t) => t.columns.some((c) => c.numbers));
  const columns = table?.columns ?? [];
  const across = p.kind === "scatter" ? columns.find((c) => c.numbers) : (columns.find((c) => !c.numbers) ?? columns[0]);
  const drawn = columns.filter((c) => c.numbers && c !== across && c.values !== p.categories);
  const one = drawn.find((c) => c.name !== null && said.includes(folded(c.name.text))) ?? drawn[0];
  if (across === undefined || one === undefined)
    return { categories: p.categories ?? "A2:A9", series: [{ values: "B2:B9", name: "B1", asks: {} }] };
  return { categories: p.categories ?? across.values, series: [{ values: one.values, name: one.name?.cell ?? null, asks: {} }] };
}

/** The line's parts with the cells they name, or why it draws none; `was`: the chart's own parts, where it stands. */
export function cellsAsked(
  parts: ChartParts,
  at: { readonly n: number | null; readonly was: ChartParts | null; readonly tables: readonly ChartTable[] },
): ChartParts | string {
  const p = cellsNamed(parts, at.tables);
  const line = (x: Partial<ChartParts>): string => `write \`${chartText(at.n, { ...p, ...x })}\``;
  if (p.series.length === 0) {
    const { categories, series } = at.was ?? cellsFor(p, at.tables);
    return `the line has no series, the cells whose values the chart draws: ${line({ categories: p.categories ?? categories, series })}`;
  }
  if (p.kind === "scatter" && p.categories === null && at.was?.categories == null)
    return `a scatter has categories, the cells of its x values, and the line names none: ${line({ categories: cellsFor(p, at.tables).categories })}`;
  return p;
}
