// The agent's chart lines a save's new charts.md keeps: a line the save did not write goes back in, as written, so the
// next save takes it again once fixed: a chart's line in place of that chart's fresh line, a new chart's line, and a
// second one for a chart, at the end of its sheet's lines, as the next save would write a second one put in the first
// one's place over the chart. A line the save wrote is the fresh layout's alone, as a kept `chart:` line would add its
// chart a second time. Parts under a chart's line go back in it. A line keeps to its chart: it takes the number the chart
// has once the save took out others, and one whose number no chart had goes back as `chart:`, a new chart's.
import { chartEntries, type SheetEdit } from "@agentic-office/service/ao/xlsx";

/** The sheet whose `## ` heading stands above line `k` (0-based) of `lines`, or null. */
export function sheetAbove(lines: readonly string[], k: number): string | null {
  for (let j = k; j >= 0; j--) {
    const h = /^## (.+)$/u.exec(lines[j] ?? "");
    if (h !== null) return h[1] ?? null;
  }
  return null;
}

const NUMBERED = /^chart (\d+):/u;

/** The number a chart of the sheet has after the save that numbered it `n`; null where no chart had that number. */
export type NumberNow = (sheet: string, n: number) => number | null;

/** By charts.md as it was laid out before a save, and the edits it wrote. */
export function numbersNow(before: string, wrote: readonly SheetEdit[]): NumberNow {
  const stood = new Set(chartEntries(before).map((e) => `${e.sheet}!${NUMBERED.exec(e.text)?.[1] ?? ""}`));
  const gone = wrote.flatMap((e) => (e.kind === "chart" && "delete" in e.item ? [{ sheet: e.sheet, n: e.item.delete }] : []));
  return (sheet, n) =>
    stood.has(`${sheet}!${n}`) ? n - gone.filter((g) => g.sheet === sheet && Number(g.n) < n).length : null;
}

/** A line's own number as it is after the save. */
const numbered = (text: string, sheet: string, now: NumberNow): string =>
  text.replace(NUMBERED, (_, n: string) => {
    const is = now(sheet, Number(n));
    return is === null ? "chart:" : `chart ${is}:`;
  });

/**
 * charts.md laid out anew (`fresh`) with the lines `keep` names (1-based) of the agent's file `now` put back, each
 * under its sheet's name as `named` gives it, which the save may have changed.
 */
export function keptCharts(
  fresh: string,
  now: string,
  keep: ReadonlySet<number>,
  named: (sheet: string) => string,
  numbers: NumberNow,
): string {
  const mine = now.split("\n");
  const entries = chartEntries(now);
  const out = fresh.replace(/\n$/u, "").split("\n");
  for (const k of [...keep].toSorted((a, b) => a - b)) {
    const line = entries.find((e) => e.lines[0] === k)?.text ?? "";
    const wrote = sheetAbove(mine, k - 1);
    if (!line.startsWith("chart") || wrote === null) continue;
    const text = numbered(line, wrote, numbers);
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
    const [was, n] = [line, text].map((l) => NUMBERED.exec(l)?.[1]);
    const first = mine.findIndex((l, j) => l.trim().startsWith(`chart ${was}:`) && sheetAbove(mine, j) === wrote);
    const own =
      n === undefined || first < k - 1
        ? -1
        : out.findIndex((l, j) => j > head && j < end && l.startsWith(`chart ${n}:`));
    if (own >= 0) out[own] = text;
    else out.splice(end, 0, text);
  }
  return `${out.join("\n")}\n`;
}
