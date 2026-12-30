// A decision takes a comment only with the pending change that held its reference, as Word deletes a comment with its mark: one lost beside it is found, though the save says that its paragraphs went.
import { expect, test } from "vitest";
import type { DocState, OpEffect } from "@agentic-office/contracts";
import { atOnce } from "@agentic-office/contracts/turns";
import type { DocOp, DraftRev, OpId, PartName } from "@agentic-office/types";
import { inheritAnchors } from "../anchors/inherit.ts";
import { anchorIn, applyIn, ctxOf, OPEN_POLICY, openStories, partText, reopened, STAMP, storiesDocx } from "../comments/stories.fixture.ts";
import { replaceParts } from "../opc/index.ts";
import { applyNumbered } from "../ops/apply.ts";
import { verifySteps } from "./index.ts";

/** What the guard finds between a state and what a save made of it. */
const found = (before: DocState, now: DocState, effect: OpEffect): unknown[] => atOnce(verifySteps(before, reopened(now), effect)).map((d) => [d.anchor, d.what]);

test("an acceptance may take the comment whose reference its deletion held, and no other", () => {
  const base = openStories(storiesDocx({ thread: true }));
  const last = anchorIn(base, "body", "The last paragraph");
  const step = (state: DocState, op: DocOp, rev?: number): DocState => {
    const r = rev === undefined ? applyIn(state, [op]) : applyIn(state, [op], "tracked", OPEN_POLICY, rev);
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    return r.next;
  };
  // "last " is struck and the struck word commented on: that comment's reference is in the deletion.
  const before = reopened(step(step(base, { op: "replace_text", anchor: last, expect: "last ", replace: "" }), { op: "add_comment", anchor: last, expect: "last", text: "Shorten this." }, 2));
  const done = applyNumbered(before, [{ op: { op: "review_revisions", choice: "accept", select: { by: "all" } }, id: 3 as OpId }], { ...ctxOf("direct", OPEN_POLICY, 3), stamp: { ...STAMP, date: "2026-11-22T09:00:00Z" } }).outcome;
  if (!done.ok) throw new Error(JSON.stringify(done.reason));
  expect(found(before, done.next, done.effect)).toEqual([]);
  // The other author's comment on words that stay goes too, as a faulty acceptance would take it.
  const without = (part: string, was: RegExp): { part: PartName; text: string } => ({ part: part as PartName, text: (partText(done.next, part) ?? "").replace(was, "") });
  const lost = replaceParts(done.next.doc, [without("/word/document.xml", /<w:commentRange(?:Start|End) w:id="1"\/>|<w:r><w:commentReference w:id="1"\/><\/w:r>/gu), without("/word/comments.xml", /<w:comment w:id="1" (?:(?!<\/w:comment>).)*<\/w:comment>/su)]);
  if (!lost.ok) throw new Error(lost.refusal.detail);
  const gone = { op: 3 as OpId, anchor: anchorIn(before, "cmt", "Check against rule 14-220."), text: "Check against rule 14-220." };
  const none = { changed: [], inserted: [], revisions: [], comments: [], formatted: [], constructs: [], parts: [] };
  const anchors = inheritAnchors(done.next.anchors, { ...none, deleted: [gone] }, 2 as DraftRev);
  expect(found(before, { doc: lost.doc, anchors }, { ...done.effect, deleted: [...done.effect.deleted, gone] })).toContainEqual([anchorIn(base, "body", "Clinics shall report"), "untouched_block_differs"]);
});
