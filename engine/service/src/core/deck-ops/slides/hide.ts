// hide_slide and unhide_slide: show="0" on the slide's p:sld, or that attribute taken off, which is how PowerPoint
// writes a shown slide. A slide already as asked is no change.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId, SlideOp } from "@agentic-office/types";
import { dropAttribute, setAttribute } from "../../deck-refs/xml-edits.ts";
import { unitLine } from "../../deck-write/lines.ts";
import { fault, type SlideChain } from "./chain.ts";
import { slideAt } from "./resolve.ts";

type Hide = Extract<SlideOp, { op: "hide_slide" | "unhide_slide" }>;

export function hideSlide(
  chain: SlideChain,
  op: Hide,
  index: number,
  id: OpId,
): RefusalReason | null {
  const at = slideAt(chain.bound(), op.slide, null);
  if (!at.ok) return at.reason;
  const { slide } = at.value;
  const hide = op.op === "hide_slide";
  if (slide.hidden === hide) return { code: "no_change", index, why: "already_formatted" };
  const plan = chain.plan();
  const t = plan.tokens(slide.part);
  const splice = hide ? setAttribute(t, t.root, "show", "0") : dropAttribute(t, t.root, "show");
  if (splice === null) return fault(`the show attribute of ${slide.part}`);
  plan.splice(slide.part, splice);
  const s = chain.step(plan);
  if (!s.ok) return s.reason;
  const want = unitLine(
    chain.state,
    { kind: "slide", anchor: op.slide, slide: { ...slide, hidden: hide }, index: at.value.index },
    false,
  );
  chain.name({
    op: id,
    anchor: op.slide,
    kind: "slide",
    box: null,
    ...(want === null ? {} : { want }),
  });
  chain.row(id, op.slide, hide ? "hidden" : "unhidden");
  return null;
}
