// Values that a chart's fixed scale cuts off (core/charts/past-ends.ts), as when somebody puts a higher figure in a table
// whose chart was given an end by hand: the bar stops at the edge, and nobody can tell how far it goes.
import { cut } from "@agentic-office/service/ao/check";
import { cellPoint, pastEnds, refCells, type ChartPoints, type ChartRead, type PastEnd } from "@agentic-office/service/core/charts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

type Points = readonly (string | number | null)[];
const figure = (v: number): string => String(Number(v.toPrecision(7)));

/** The points of a workbook's chart, its values or its labels: the cells' as they are now, or those stored where it names no one row or column. */
export const heldIn = (book: WorkbookModel) => (p: ChartPoints): Points => {
  const from = p.ref === null ? null : refCells(book, p.ref);
  const line = from !== null && (from.area.top === from.area.bottom || from.area.left === from.area.right);
  return line ? from.cells.map((c) => cellPoint(from.sheet.cells.get(c.row, c.col))) : p.points;
};

function said(p: PastEnd, places: readonly Points[]): Pick<ChartFault, "what" | "seen" | "fix" | "rank" | "reach"> {
  const [ends, past, most, at] = p.end === "max" ? ["ends", "above", "highest", "end above"] : ["begins", "below", "lowest", "begin below"];
  const place = places.map((points) => points[p.point]).find((c) => typeof c === "string" && c.trim() !== "");
  const far = `${figure(p.far)}${typeof place === "string" ? ` for "${cut(place)}"` : ""}`;
  const thing = p.stacked ? "stacks" : "values";
  const lie = p.count === 1 ? `${far}${p.stacked ? " in all" : ""} lies ${past} it, cut off there` : `${p.count} of its ${thing} lie ${past} it, cut off there, the ${most} ${far}`;
  return { what: `past ${p.end}`, seen: `its scale ${ends} at ${figure(p.at)}, and ${lie}`, fix: `Let its scale ${at} ${figure(p.far)}, or take the end set by hand off`, rank: 1, reach: p.count };
}

/** What each end of its scales set by hand cuts off; `held`: the points it draws. */
export function cutOff(t: XmlTokens, read: ChartRead, held: (p: ChartPoints) => Points): ReturnType<typeof said>[] {
  const ends = pastEnds(t, read, (s) => held(s.values));
  return ends.map((p) => said(p, read.series.map((s) => held(s.categories))));
}
