// A chart a save added or moved that prints cut by a page's end: Excel prints its top on one page and the rest on the
// next, which neither the sheet file nor the chart's line shows, so the receipt says where the page ends. Each is
// measured on the saved file, by the number it has there.
import { printEstimate } from "@agentic-office/service/core/printing";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import { savedNumber } from "@agentic-office/service/ao/found";
import type { Sent } from "@agentic-office/service/folder/xlsx";

/** The receipt's line for each chart the save added or moved that prints across two pages or more down. */
export function chartsCut(sent: Sent, before: WorkbookModel, after: WorkbookModel): string[] {
  const out = new Set<string>();
  const calls = sent.applied.map((a) => a.result.charts);
  for (const [k, f] of calls.flatMap((facts, k) => facts.map((f) => [k, f] as const))) {
    const p = f.at === null ? null : parseA1(f.at);
    const sheet = after.sheets.find((s) => s.name === f.sheet);
    const n = savedNumber(calls, k, f);
    if (f.did === "deleted" || p === null || !p.ok || sheet === undefined || n === null) continue;
    const was = before.sheets.find((s) => s.name === f.sheet)?.charts.find((c) => c.n === f.chart);
    if (f.did === "changed" && was?.at != null && formatA1(was.at, null) === formatA1(p.range, null))
      continue;
    const e = printEstimate(after, sheet);
    const c = e.charts.find((x) => x.chart === n);
    const [first, second] = [c?.down[0], c?.down[1]];
    if (first === undefined || second === undefined) continue;
    const ends = e.rowsDown[first - 1]?.last;
    const title = f.title === null ? "" : ` "${f.title}"`;
    out.add(
      `${f.sheet} chart ${n}${title} at ${f.at} prints cut across pages ${first} and ${second} down, as page ${first} ends at row ${String(ends)}: an \`at\` on its line in charts.md within one page's rows prints it whole`,
    );
  }
  return [...out];
}
