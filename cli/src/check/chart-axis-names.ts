// The names along a chart's axis that print on its own bars, as those go below zero (core/charts/names-on-bars.ts).
import { cut, listed } from "@agentic-office/service/ao/check";
import { namesOnBars, type ChartRead } from "@agentic-office/service/core/charts";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

/** So many names are given; of more, their count. */
const NAMED = 3;

/** `how`: what puts the names at the low end, in the words of the library that writes such a file. */
export function namesUnderBars(t: XmlTokens, drawn: ChartRead, how: string): Pick<ChartFault, "what" | "seen" | "fix" | "rank" | "reach"> | null {
  const at = namesOnBars(t, drawn);
  if (at.length === 0) return null;
  const names = at.flatMap((i) => {
    const name = drawn.series.map((s) => s.categories.points[i]).find((c) => typeof c === "string" && c.trim() !== "");
    return typeof name === "string" ? [`"${cut(name)}"`] : [];
  });
  const [s, bar] = at.length === 1 ? ["", "its bar, which goes"] : ["s", "their bars, which go"];
  const which = names.length === at.length && at.length <= NAMED ? `the name${s} ${listed(names)}` : at.length === 1 ? "a name" : `${at.length} of the names`;
  return { what: "names on bars", seen: `${which} along its axis print${at.length === 1 ? "s" : ""} on ${bar} below zero`, fix: `Put the axis's names at the low end of the scale (${how})`, rank: 2, reach: at.length };
}
