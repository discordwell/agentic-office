// The agent's chart lines a save's new charts.md keeps: a line the save did not write goes back in, as written, so the
// next save takes it again once fixed: a chart's line in place of that chart's fresh line, a new chart's line, and a
// second one for a chart, at the end of its sheet's lines, as the next save would write a second one put in the first
// one's place over the chart. A line the save wrote is the fresh layout's alone, as a kept `chart:` line would add its
// chart a second time. Parts under a chart's line go back in it.
import { chartEntries } from "@agentic-office/service/ao/xlsx";

/** The sheet whose `## ` heading stands above line `k` (0-based) of `lines`, or null. */
export function sheetAbove(lines: readonly string[], k: number): string | null {
  for (let j = k; j >= 0; j--) {
    const h = /^## (.+)$/u.exec(lines[j] ?? "");
    if (h !== null) return h[1] ?? null;
  }
  return null;
}

/**
 * charts.md laid out anew (`fresh`) with the lines `keep` names (1-based) of the agent's file `now` put back, each
 * under its sheet's name as `named` gives it, which the save may have changed.
 */
export function keptCharts(
  fresh: string,
  now: string,
  keep: ReadonlySet<number>,
  named: (sheet: string) => string,
): string {
  const mine = now.split("\n");
  const entries = chartEntries(now);
  const out = fresh.replace(/\n$/u, "").split("\n");
  for (const k of [...keep].toSorted((a, b) => a - b)) {
    const text = entries.find((e) => e.lines[0] === k)?.text ?? "";
    const wrote = sheetAbove(mine, k - 1);
    if (!text.startsWith("chart") || wrote === null) continue;
    const sheet = named(wrote);
    const head = out.indexOf(`## ${sheet}`);
    if (head < 0) {
      const none = out.indexOf("(no charts)");
      if (none >= 0) out.splice(none, 1, `## ${sheet}`, text);
      else out.push(`## ${sheet}`, text);
      continue;
    }
    let end = head + 1;
    while (end < out.length && !(out[end] ?? "").startsWith("## ")) end++;
    const n = /^chart (\d+):/u.exec(text)?.[1];
    const first = mine.findIndex((l, j) => l.trim().startsWith(`chart ${n}:`) && sheetAbove(mine, j) === wrote);
    const own =
      n === undefined || first < k - 1
        ? -1
        : out.findIndex((l, j) => j > head && j < end && l.startsWith(`chart ${n}:`));
    if (own >= 0) out[own] = text;
    else out.splice(end, 0, text);
  }
  return `${out.join("\n")}\n`;
}
