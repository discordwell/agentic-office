// Values that a chart's fixed scale cuts off (core/charts/past-ends.ts), as when somebody puts a higher figure in a table
// whose chart was given an end by hand: the bar stops at the edge, and nobody can tell how far it goes.
import { cut } from "@agentic-office/service/ao/check";
import { pastEnds, type ChartPoints, type ChartRead, type PastEnd } from "@agentic-office/service/core/charts";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

type Points = ChartPoints["points"];
const figure = (v: number): string => String(Number(v.toPrecision(7)));

function said(p: PastEnd, places: readonly Points[]): Pick<ChartFault, "what" | "seen" | "fix" | "rank" | "reach"> {
  const [ends, past, most, at] = p.end === "max" ? ["ends", "above", "highest", "end above"] : ["begins", "below", "lowest", "begin below"];
  const place = places.map((points) => points[p.point]).find((c) => typeof c === "string" && c.trim() !== "");
  const far = `${figure(p.far)}${typeof place === "string" ? ` for "${cut(place)}"` : ""}`;
  const thing = p.stacked ? "stacks" : "values";
  const lie = p.count === 1 ? `${far}${p.stacked ? " in all" : ""} lies ${past} it, cut off there` : `${p.count} of its ${thing} lie ${past} it, cut off there, the ${most} ${far}`;
  return { what: `past ${p.end}`, seen: `its scale ${ends} at ${figure(p.at)}, and ${lie}`, fix: `Let its scale ${at} ${figure(p.far)}, or take the end set by hand off`, rank: 1, reach: p.count };
}

/** How many times past its end one value lies where somebody ends the scale so that the others can be read. */
const FAR = 2;
/** Whether the chart's title gives the value that is cut off, "Costs by kind (new roof: 48,000)", for a reader to find it there. */
function isTold({ end, at, far, count }: PastEnd, { title }: ChartRead): boolean {
  const told = [...(title?.text ?? "").matchAll(/\d[\d.,\u00a0\u202f ]*/gu)].map((m) => m[0].replace(/\D/gu, ""));
  return end === "max" && count === 1 && at > 0 && far >= FAR * at && told.includes(figure(far).replace(/\D/gu, ""));
}

/** What each end of its scales set by hand cuts off of the values it draws. */
export function cutOff(t: XmlTokens, drawn: ChartRead): ReturnType<typeof said>[] {
  return pastEnds(t, drawn).filter((p) => !isTold(p, drawn)).map((p) => said(p, drawn.series.map((s) => s.categories.points)));
}
