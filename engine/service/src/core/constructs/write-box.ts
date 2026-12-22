// A BoxPlan written: each paragraph's changed words as a paragraph of the body takes them (revisions/write/paragraph.ts),
// in every form the file holds the box in.
import { ownBy } from "../ops/targets.ts";
import { paragraphSplices } from "../revisions/write/index.ts";
import type { BoxPlan } from "./box.ts";
import type { ConstructState } from "./host.ts";

export function writeBox(s: ConstructState, plan: BoxPlan): void {
  const { ids, ctx } = s.host;
  const part = s.host.part(plan.target.story.story.part);
  for (const { para, layout, regions } of plan.edits) {
    const edit = { n: plan.n, para, layout, regions, own: ownBy(ctx.stamp) };
    part.splices.push(...paragraphSplices(edit, ids, ctx.stamp));
  }
  s.region(plan.target.anchor, plan.op, plan.before, {
    from: 0,
    to: plan.before.length,
    text: plan.after,
  });
}
