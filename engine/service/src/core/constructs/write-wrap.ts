// A WrapPlan written: a link's tags placed at the words' edges, its target rewritten in place, or its tags removed with
// its content kept. No revision records these (wrap.ts).
import type { PartName } from "@agentic-office/types";
import type { ConstructState } from "./host.ts";
import { untagSplices } from "./link-tags.ts";
import type { WrapPlan } from "./wrap.ts";
import { leadTo, linkWords } from "./write-link.ts";
import { HYPERLINK_REL, linkClose, linkOpen, markupAt } from "./xml.ts";

const related = (s: ConstructState, part: PartName, url: string): string =>
  s.relate(part, { type: HYPERLINK_REL, url });

export function writeWrap(s: ConstructState, plan: WrapPlan, rank: number): void {
  const w = plan.words;
  const part = w.target.story.story.part;
  const n = w.n;
  const m = markupAt(n, w.para.at);
  const a = plan.action;
  const splices = s.host.part(part).splices;
  s.laidOut(part, w.layout);
  switch (a.do) {
    case "wrap_link": {
      const rel = "url" in a.target ? related(s, part, a.target.url) : null;
      s.place(part, a.open, linkOpen(m, a.target, rel), rank);
      s.place(part, a.close, linkClose(m), -rank);
      break;
    }
    case "link_words": {
      const to = a.target;
      const rel = to !== null && "url" in to ? related(s, part, to.url) : null;
      const tags = to === null ? null : { open: linkOpen(m, to, rel), close: linkClose(m) };
      linkWords(s, w, a, a.over, tags);
      break;
    }
    case "retarget":
      leadTo(s, part, a.link, a.target);
      break;
    case "unlink":
      splices.push(...untagSplices(n, a.link, true));
      break;
  }
  s.declare({
    op: plan.op,
    kind: "link",
    on: w.target.anchor,
    key: "",
    before: plan.before,
    after: plan.after,
  });
  s.region(w.target.anchor, plan.op, w.layout.text, null);
}
