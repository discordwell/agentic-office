// A chart a save placed over another chart or over filled cells: Excel and LibreOffice draw one over the other, so
// the receipt names what each covers with a ⚑, as a fault to clear. A chart the save changed counts only where it
// moved.
import { coveredBy, drawnArea } from "@agentic-office/service/core/sheet-ops";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { Sent } from "./send.ts";

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The receipt's ⚑ line for each chart the save added or moved over another chart or over filled cells. */
export function chartsOver(sent: Sent, before: WorkbookModel, after: WorkbookModel): string[] {
  const out = new Set<string>();
  for (const f of sent.applied.flatMap((a) => a.result.charts)) {
    const p = f.at === null ? null : parseA1(f.at);
    const sheet = after.sheets.find((s) => s.name === f.sheet);
    if (f.did === "deleted" || p === null || !p.ok || sheet === undefined) continue;
    const was = before.sheets.find((s) => s.name === f.sheet)?.charts.find((c) => c.n === f.chart);
    const wasAt = was === undefined ? null : drawnArea(was);
    if (f.did === "changed" && wasAt !== null && formatA1(wasAt, null) === formatA1(p.range, null))
      continue;
    const c = coveredBy(sheet, p.range, f.chart);
    const what = [
      ...c.charts.map((x) => `chart ${x.n}${x.title === null ? "" : ` "${x.title}"`}`),
      ...(c.cells === null
        ? []
        : [`${c.cells.count} filled ${c.cells.count === 1 ? "cell" : "cells"} in ${c.cells.at}`]),
    ];
    if (what.length === 0) continue;
    const title = f.title === null ? "" : ` "${f.title}"`;
    out.add(
      `⚑ ${f.sheet} chart ${f.chart}${title} at ${f.at} lies over ${listed(what)}, which Excel draws under it: give it an \`at\` clear of them on its line in charts.md`,
    );
  }
  return [...out];
}
