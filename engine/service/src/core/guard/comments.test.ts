// The effect guard lets a decision take a comment only with the pending change that held its reference, as Word
// deletes a comment with its mark. A comment an acceptance loses whose mark sat in no pending change is caught, though
// the effect declares its own paragraphs deleted.
import { describe, expect, it } from "vitest";
import type { DocState, OpEffect } from "@agentic-office/contracts";
import type { DocOp, DraftRev, OpId } from "@agentic-office/types";
import { inheritAnchors } from "../anchors/inherit.ts";
import { replaceParts } from "../opc/index.ts";
import { applyNumbered } from "../ops/apply.ts";
import {
  anchorIn,
  applyIn,
  ctxOf,
  OPEN_POLICY,
  openStories,
  partText,
  reopened,
  STAMP,
  storiesDocx,
} from "../comments/stories.fixture.ts";
import { verifyEffect } from "./index.ts";

const NOTHING: OpEffect = {
  changed: [],
  inserted: [],
  deleted: [],
  revisions: [],
  comments: [],
  formatted: [],
  constructs: [],
  parts: [],
};
const base = openStories(storiesDocx({ thread: true }));
const last = anchorIn(base, "body", "The last paragraph");
const thread = anchorIn(base, "body", "Clinics shall report");

/** A turn that strikes "last " and comments on the struck word: the comment's reference sits in the deletion. */
function struck(): DocState {
  const cut: DocOp = { op: "replace_text", anchor: last, expect: "last ", replace: "" };
  const a = applyIn(base, [cut]);
  if (!a.ok) throw new Error(JSON.stringify(a.reason));
  const note: DocOp = { op: "add_comment", anchor: last, expect: "last", text: "Shorten this." };
  const b = applyIn(a.next, [note], "tracked", OPEN_POLICY, 2);
  if (!b.ok) throw new Error(JSON.stringify(b.reason));
  return reopened(b.next);
}

/** A later turn's acceptance of every pending change. */
function accepted(state: DocState): { next: DocState; effect: OpEffect } {
  const op: DocOp = { op: "review_revisions", choice: "accept", select: { by: "all" } };
  const ctx = {
    ...ctxOf("direct", OPEN_POLICY, 3),
    stamp: { ...STAMP, date: "2026-11-22T09:00:00Z" },
  };
  const r = applyNumbered(state, [{ op, id: 3 as OpId }], ctx).outcome;
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  return { next: r.next, effect: r.effect };
}

describe("the guard on comments an acceptance takes", () => {
  const before = struck();
  const done = accepted(before);

  it("lets the acceptance take the comment whose reference its deletion held", () => {
    expect(verifyEffect(before, reopened(done.next), done.effect)).toEqual([]);
  });

  it("catches a comment lost with it whose reference no deletion held, its paragraphs declared deleted", () => {
    // The other author's thread on kept words goes too, as a faulty acceptance would take it.
    const main = (partText(done.next, "/word/document.xml") ?? "")
      .replace(/<w:commentRange(?:Start|End) w:id="1"\/>/gu, "")
      .replace('<w:r><w:commentReference w:id="1"/></w:r>', "");
    const comments = (partText(done.next, "/word/comments.xml") ?? "").replace(
      /<w:comment w:id="1" (?:(?!<\/w:comment>).)*<\/w:comment>/su,
      "",
    );
    const lost = replaceParts(done.next.doc, [
      { part: "/word/document.xml" as never, text: main },
      { part: "/word/comments.xml" as never, text: comments },
    ]);
    if (!lost.ok) throw new Error(lost.refusal.detail);
    const gone = {
      op: 3 as OpId,
      anchor: anchorIn(before, "cmt", "Check against rule 14-220."),
      text: "Check against rule 14-220.",
    };
    const effect: OpEffect = { ...done.effect, deleted: [...done.effect.deleted, gone] };
    const retired = { ...NOTHING, deleted: [gone] };
    const anchors = inheritAnchors(done.next.anchors, retired, 2 as DraftRev);
    const diffs = verifyEffect(before, reopened({ doc: lost.doc, anchors }), effect);
    expect(diffs.map((d) => [d.anchor, d.what])).toContainEqual([
      thread,
      "untouched_block_differs",
    ]);
  });
});
