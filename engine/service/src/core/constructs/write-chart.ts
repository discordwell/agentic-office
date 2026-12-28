// A chart given other figures or another title: its part and its workbook written whole, as chart.ts made them.
import { shownText } from "../projection/box-words.ts";
import { chartBlocks, type ChartPlan } from "./chart.ts";
import type { ConstructState } from "./host.ts";

export function writeChart(s: ConstructState, plan: ChartPlan): void {
  const { op, target, part, edits } = plan;
  s.fresh.push(...edits);
  s.region(target.anchor, op, shownText(target.block.body), null);
  for (const on of chartBlocks(s.host.state, part)) s.declare({ op, kind: "control", on, key: "", before: "a chart", after: "a chart" });
}
