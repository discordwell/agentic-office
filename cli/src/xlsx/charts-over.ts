// A chart a save placed over another chart or over filled cells: Excel and LibreOffice draw one over the other, so
// the receipt names what each covers with a ⚑, as a fault to clear. A chart the save changed counts only where it
// moved. Each is measured on the saved file, by the number it has there.
import type { SheetChartFact } from "@agentic-office/contracts";
import { chartTextsSaid, type ChartTexts } from "@agentic-office/service/ao/xlsx";
import { coveredBy } from "@agentic-office/service/core/sheet-ops";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { Sent } from "@agentic-office/service/folder/xlsx";

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/**
 * A chart's number in the saved file, from its number as its call found the sheet: each chart its call or a later one
 * deleted before it moves it up one; null when a later call deleted it.
 */
export function savedNumber(
  calls: readonly (readonly SheetChartFact[])[],
  k: number,
  f: SheetChartFact,
): number | null {
  let n = f.chart;
  for (const [j, facts] of calls.entries()) {
    if (j < k) continue;
    const gone = facts.filter((g) => g.sheet === f.sheet && g.did === "deleted");
    if (j > k && gone.some((g) => g.chart === n)) return null;
    n -= gone.filter((g) => g.chart < n).length;
  }
  return n;
}

/** What a chart of the saved file, by its number, lies over there: other charts and filled cells; null for nothing. */
export function chartCovers(sheet: SheetModel, n: number): string | null {
  const at = sheet.charts.find((c) => c.n === n)?.at ?? null;
  if (at === null) return null;
  const c = coveredBy(sheet, at, n);
  const what = [
    ...c.charts.map((x) => `chart ${x.n}${x.title === null ? "" : ` "${x.title}"`}`),
    ...(c.cells === null ? [] : [`${c.cells.count} filled ${c.cells.count === 1 ? "cell" : "cells"} in ${c.cells.at}`]),
  ];
  return what.length === 0 ? null : listed(what);
}

export interface PlacedChart {
  readonly sheet: SheetModel;
  readonly n: number;
  readonly title: string | null;
  readonly at: string;
}

/** Each chart the save added or moved, by its number in the saved file. */
export function chartsPlaced(sent: Sent, before: WorkbookModel, after: WorkbookModel): PlacedChart[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls
    .flatMap((facts, k) => facts.map((f) => [k, f] as const))
    .flatMap(([k, f]) => {
      const p = f.at === null ? null : parseA1(f.at);
      const sheet = after.sheets.find((s) => s.name === f.sheet);
      const n = savedNumber(calls, k, f);
      if (f.did === "deleted" || f.at === null || p === null || !p.ok || sheet === undefined || n === null) return [];
      const was = before.sheets.find((s) => s.name === f.sheet)?.charts.find((c) => c.n === f.chart);
      const wasAt = was?.at ?? null;
      if (f.did === "changed" && wasAt !== null && formatA1(wasAt, null) === formatA1(p.range, null)) return [];
      return [{ sheet, n, title: f.title, at: f.at }];
    });
}

/** The receipt's ⚑ line for a chart over another chart or over filled cells; null for one that covers nothing. */
export function chartLine({ sheet, n, title, at }: PlacedChart): string | null {
  const what = chartCovers(sheet, n);
  return what === null
    ? null
    : `⚑ ${sheet.name} chart ${n}${title === null ? "" : ` "${title}"`} at ${at} lies over ${what}, which Excel draws under it: give it an \`at\` clear of them on its line in charts.md`;
}

/** That line for each chart the save added or moved. */
export function chartsOver(sent: Sent, before: WorkbookModel, after: WorkbookModel): string[] {
  return [...new Set(chartsPlaced(sent, before, after).flatMap((c) => chartLine(c) ?? []))];
}

const titled = (title: string | null): string => (title === null ? "" : ` "${title}"`);

/** The receipt's ⚑ line for a chart that reads words among its figures, which Excel draws as 0. */
export function chartTextsLine(x: ChartTexts): string {
  const { seen, how } = chartTextsSaid(x);
  return `⚑ ${x.sheet.name} chart ${x.chart.n}${titled(x.chart.title)}: ${seen}: ${how}`;
}

/** The same as a fault that stands. */
export function chartTextsFault(x: ChartTexts): { readonly at: string; readonly seen: string; readonly fix: string; readonly rank: 1 } {
  const { seen, how } = chartTextsSaid(x);
  return { at: `sheet "${x.sheet.name}", chart ${x.chart.n}${titled(x.chart.title)}`, seen, fix: `${how.slice(0, 1).toUpperCase()}${how.slice(1)}`, rank: 1 };
}
