// The values written on a chart's bars that print over each other in its frame (core/charts/label-room.ts), in a workbook
// and a deck alike: with the size at which each stands clear, or the frame that gives them room.
import { labelRoom, type ChartRead, type Frame } from "@agentic-office/service/core/charts";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "./chart-faults.ts";

/** The most a chart is asked to grow, as a share of what it is. */
const GROWS = 1.6;
const inches = (pt: number): string => `${Math.ceil((pt / 72) * 10) / 10}`;

export function labelsOver(t: XmlTokens, read: ChartRead, frame: Frame): Pick<ChartFault, "what" | "seen" | "fix" | "rank"> | null {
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
