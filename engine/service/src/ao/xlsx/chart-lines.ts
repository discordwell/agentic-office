// The charts of charts.md as an agent leaves it, a chart an entry: its line, and the parts written on lines of their own
// under it, `legend bottom` or `series C2:C9 named C1`, as a slide's chart has them, joined to it by dots.
import { settingOf } from "../chart-settings.ts";
import { seriesAsks } from "../chart-series-asks.ts";

export interface ChartEntry {
  /** The sheet whose `## ` heading it stands under; null for none. */
  readonly sheet: string | null;
  /** The chart's line with every part under it. */
  readonly text: string;
  /** The lines it stands on, its own first. */
  readonly lines: readonly number[];
}

const isPart = (t: string): boolean =>
  /^(?:at|categories|series)\b/u.test(t) || settingOf(t) !== null || (t !== "" && seriesAsks(t).left === "");

export function chartEntries(text: string): ChartEntry[] {
  const out: { sheet: string | null; text: string; lines: number[] }[] = [];
  let sheet: string | null = null;
  let open: (typeof out)[number] | null = null;
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t.startsWith("## ")) sheet = t.slice(3).trim();
    if (t === "" || t.startsWith("#") || t === "(no charts)") {
      open = null;
      continue;
    }
    const part = t.replace(/^[·•-] ?/u, "");
    if (open !== null && !/^chart\b/u.test(t) && (/^\s/u.test(raw) || isPart(part))) {
      open.text += ` · ${part}`;
      open.lines.push(k + 1);
      continue;
    }
    open = { sheet, text: t, lines: [k + 1] };
    out.push(open);
  }
  return out;
}
