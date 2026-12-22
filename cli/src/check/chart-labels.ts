// The values written on a chart that print over each other in its frame, in a workbook and a deck alike: on its bars
// (core/charts/label-room.ts), with the size at which each stands clear, or the frame that gives them room; on its lines,
// areas or slices (core/charts/labels-cross.ts), with what draws them apart.
import { cut } from "@agentic-office/service/ao/check";
import { labelRoom, labelsCross, type ChartRead, type Crossing, type Frame } from "@agentic-office/service/core/charts";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank">;

/** The most a chart is asked to grow, as a share of what it is. */
const GROWS = 1.6;
const inches = (pt: number): string => `${Math.ceil((pt / 72) * 10) / 10}`;

function onBars(t: XmlTokens, read: ChartRead, frame: Frame): Said | null {
  const room = labelRoom(t, read, frame);
  if (room === null || !room.over) return null;
  const { needs, fits, sz } = room;
  const fix =
    needs === undefined
      ? `Set them at ${fits / 100} pt, where each stands clear`
      : needs === null || needs.w > GROWS * frame.w || needs.h > GROWS * frame.h
        ? "Label the series that matters alone, or give the figures in a table beside it"
        : `Make the chart ${inches(needs.w)} in wide and ${inches(needs.h)} in high, with the values at 8 pt`;
  return { what: "labels", seen: `the values on its bars print over each other, at ${sz / 100} pt`, fix, rank: 2 };
}

/** What draws the labels of lines, areas or slices apart. */
function apart({ on, across, upper }: Crossing, read: ChartRead): string {
  const named = (i: number): string => `"${cut(read.series[i]?.name?.text ?? `Series ${i + 1}`)}"`;
  if (on === "slices")
    return read.plots.some((p) => p.local === "pieChart")
      ? "Join its smallest slices into one, or let the program place the labels (`c:dLblPos` bestFit), which moves them apart where it can"
      : "Join its smallest slices into one, or give the figures in a table beside it";
  if (!across) return "Label its first, its last and its highest value alone, or give the figures in a table beside it";
  if (upper !== null) return `Put the labels of ${named(upper)} above its line and those of ${named(1 - upper)} below its own`;
  return "Label the series that matters alone, or give the figures in a table beside it";
}

/** `read`: the chart; `names`: its categories, as they are now. */
function elsewhere(t: XmlTokens, read: ChartRead, frame: Frame, names: readonly (string | number | null)[]): Said | null {
  const c = labelsCross(t, read, frame);
  if (c === null) return null;
  const [a, b] = c.pair;
  const at = (point: number): string => (typeof names[point] === "string" && names[point] !== a.text ? ` for "${cut(names[point])}"` : "");
  const two = c.across ? `${a.text} and ${b.text}${at(a.point)}` : `${a.text}${at(a.point)} and ${b.text}${at(b.point)}`;
  const more = c.pairs === 1 ? "" : `, and ${c.pairs - 1} ${c.pairs === 2 ? "pair" : "pairs"} more`;
  return { what: "labels", seen: `the labels on its ${c.on} print over each other, at ${c.sz / 100} pt: ${two}${more}`, fix: apart(c, read), rank: 2 };
}

/** The labels of a chart that print over each other; null where none does for sure. */
export const labelsOver = (t: XmlTokens, read: ChartRead, frame: Frame): Said | null =>
  onBars(t, read, frame) ?? elsewhere(t, read, frame, read.series[0]?.categories.points ?? []);
