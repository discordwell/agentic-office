// A BoxPlan written: each paragraph's changed words as a paragraph of the body takes them (revisions/write/paragraph.ts),
// in every form the file holds the box in, and each link's new address, which no revision records.
import { ownBy } from "../ops/targets.ts";
import { paragraphSplices } from "../revisions/write/index.ts";
import type { BoxPlan } from "./box.ts";
import type { ConstructState } from "./host.ts";
import { targetText } from "./link-tags.ts";
import { leadTo } from "./write-link.ts";

export function writeBox(s: ConstructState, plan: BoxPlan): void {
  const { ids, ctx } = s.host;
  const name = plan.target.story.story.part;
  const part = s.host.part(name);
  for (const { para, layout, regions, led } of plan.edits) {
    const edit = { n: plan.n, para, layout, regions, own: ownBy(ctx.stamp) };
    part.splices.push(...paragraphSplices(edit, ids, ctx.stamp));
    for (const { link, target } of led) leadTo(s, name, link, target);
  }
  const [link] = plan.edits.flatMap((e) => e.led);
  if (link !== undefined)
    s.declare({
      op: plan.op,
      kind: "link",
      on: plan.target.anchor,
      key: "",
      before: link.link.target,
      after: targetText(link.target),
    });
  s.region(plan.target.anchor, plan.op, plan.before, {
    from: 0,
    to: plan.before.length,
    text: plan.after,
  });
}
