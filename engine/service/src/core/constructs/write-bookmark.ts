// A BookmarkPlan written: a bookmark start before the words and its end after them, with an id above every id of the
// package, as a revision's is, so no bookmark of any part shares it. No revision records it, as in Word.
import type { BookmarkPlan } from "./bookmarks.ts";
import type { ConstructState } from "./host.ts";
import { placeAt } from "./write-wrap.ts";
import { markupAt } from "./xml.ts";

export function writeBookmark(s: ConstructState, plan: BookmarkPlan, rank: number): void {
  const w = plan.words;
  const part = w.target.story.story.part;
  const m = markupAt(w.n, w.para.at);
  const id = String(s.host.ids.unrecorded());
  s.laidOut(part, w.layout);
  const start = m.tag(
    "bookmarkStart",
    [
      ["w:id", id],
      ["w:name", plan.name],
    ],
    true,
  );
  placeAt(s, part, plan.open, start, rank);
  placeAt(s, part, plan.close, m.tag("bookmarkEnd", [["w:id", id]], true), -rank);
  s.declare({
    op: plan.op,
    kind: "bookmark",
    on: w.target.anchor,
    key: plan.name,
    before: null,
    after: plan.name,
  });
  s.region(w.target.anchor, plan.op, w.layout.text, null);
}
