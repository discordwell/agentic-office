// A chart a save placed over another chart or over filled cells: Excel and LibreOffice draw one over the other, so
// the receipt names what each covers with a ⚑, as a fault to clear. A chart the save changed counts only where it
// moved. Each is measured on the saved file, by the number it has there.
import type { SheetChartFact } from "@agentic-office/contracts";
import { coveredBy } from "@agentic-office/service/core/sheet-ops";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { Sent } from "./send.ts";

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

/** The receipt's ⚑ line for each chart the save added or moved over another chart or over filled cells. */
export function chartsOver(sent: Sent, before: WorkbookModel, after: WorkbookModel): string[] {
  const out = new Set<string>();
  const calls = sent.applied.map((a) => a.result.charts);
  for (const [k, f] of calls.flatMap((facts, k) => facts.map((f) => [k, f] as const))) {
    const p = f.at === null ? null : parseA1(f.at);
    const sheet = after.sheets.find((s) => s.name === f.sheet);
    const n = savedNumber(calls, k, f);
    if (f.did === "deleted" || p === null || !p.ok || sheet === undefined || n === null) continue;
    const was = before.sheets.find((s) => s.name === f.sheet)?.charts.find((c) => c.n === f.chart);
    const wasAt = was?.at ?? null;
    if (f.did === "changed" && wasAt !== null && formatA1(wasAt, null) === formatA1(p.range, null))
      continue;
    const c = coveredBy(sheet, p.range, n);
    const what = [
      ...c.charts.map((x) => `chart ${x.n}${x.title === null ? "" : ` "${x.title}"`}`),
      ...(c.cells === null
        ? []
        : [`${c.cells.count} filled ${c.cells.count === 1 ? "cell" : "cells"} in ${c.cells.at}`]),
    ];
    if (what.length === 0) continue;
    const title = f.title === null ? "" : ` "${f.title}"`;
    out.add(
      `⚑ ${f.sheet} chart ${n}${title} at ${f.at} lies over ${listed(what)}, which Excel draws under it: give it an \`at\` clear of them on its line in charts.md`,
    );
  }
  return [...out];
}
