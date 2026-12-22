// The axis titles that state no size and draw too large for their chart (core/charts/unsized-titles.ts), in one line.
import { cut, listed } from "@agentic-office/service/ao/check";
import { unsizedTitles, type ChartRead, type Frame } from "@agentic-office/service/core/charts";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

export function titlesTooLarge(t: XmlTokens, read: ChartRead, frame: Frame): Pick<ChartFault, "what" | "seen" | "fix" | "rank" | "reach"> | null {
  const all = unsizedTitles(t, read, frame);
  const [first] = all;
  if (first === undefined) return null;
  const [s, states, one] = all.length === 1 ? ["", "states no size and is", "it"] : ["s", "state no size and are", "each"];
  const past = all.find((a) => a.past !== null)?.past ?? null;
  const why = past === null ? "far larger than the chart's other words" : all.length === 1 ? `longer than the chart is ${past}` : "too long for the chart";
  return {
    what: "axis title size",
    seen: `the axis title${s} ${listed(all.map((a) => `"${cut(a.text)}"`))} ${states} drawn at ${first.sz / 100} pt, ${why}`,
    fix: all.every((a) => a.larger) ? `Give ${one} the size of the axis's own labels` : `Give the chart more room, ${one === "it" ? "the title" : "each title"} fewer words, or ${one} a size that fits`,
    rank: 2,
    reach: all.length,
  };
}
