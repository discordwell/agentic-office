// Comment writes in the proposal's history: the same base and operations replay to the same bytes; reverting a
// comment operation returns every part to its bytes before it; a comment on a block the person changed is
// displaced; and the effect guard catches a writer that puts the reference on another block.
import { describe, expect, it } from "vitest";
import type { DocState, ProposalEntry } from "@agentic-office/contracts";
import type { CallId, DocOp, OpId, ToolActor } from "@agentic-office/types";
import { verifyEffect } from "../guard/index.ts";
import { packageParts, replaceParts, savePackage } from "../opc/index.ts";
import { rebase } from "../rebase/index.ts";
import { replay } from "../replay/index.ts";
import {
  anchorIn,
  applyIn,
  ctxOf,
  OPEN_POLICY,
  openStories,
  partText,
  reopened,
  storiesDocx,
} from "./stories.fixture.ts";

const base = openStories(storiesDocx({ thread: true }));
const opens = anchorIn(base, "body", "The memo opens");
const thread = anchorIn(base, "body", "Clinics shall report");
const EDIT: DocOp = { op: "replace_text", anchor: opens, expect: "opens", replace: "begins" };
const ADD: DocOp = { op: "add_comment", anchor: opens, expect: "memo", text: "Which memo?" };
const REPLY: DocOp = { op: "reply_comment", anchor: thread, comment: "rule", text: "Done." };

function entry(op: number, call: string, source: DocOp): ProposalEntry {
  return { op: op as OpId, call: call as CallId, source, state: "live", revisions: [] };
}

const parts = (s: DocState): Map<string, string | null> =>
  new Map(packageParts(s.doc).map((p) => [p.name, p.xml?.text ?? null]));

function applied(state: DocState, ops: readonly DocOp[], firstOp = 1) {
  const r = applyIn(state, ops, "tracked", OPEN_POLICY, firstOp);
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  return r;
}

describe("replay", () => {
  it("writes the same bytes from the same base and operations", () => {
    const once = savePackage(applied(applied(base, [EDIT]).next, [ADD, REPLY], 2).next.doc);
    const again = savePackage(applied(applied(base, [EDIT]).next, [ADD, REPLY], 2).next.doc);
    expect(again).toEqual(once);
    const replayed = replay(
      base,
      [entry(1, "c1", EDIT), entry(2, "c2", ADD), entry(3, "c2", REPLY)],
      ctxOf("tracked", OPEN_POLICY),
    );
    expect(replayed.ok && savePackage(replayed.state.doc)).toEqual(once);
  });

  it("returns every part to its bytes before a comment operation once that operation is reverted", () => {
    const before = applied(base, [EDIT]).next;
    const entries = [entry(1, "c1", EDIT), { ...entry(2, "c2", ADD), state: "reverted" as const }];
    const r = replay(base, entries, ctxOf("tracked", OPEN_POLICY));
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    expect(parts(r.state)).toEqual(parts(before));
  });
});

describe("rebase", () => {
  it("displaces a comment on a block the person changed, and keeps one on a block the person left", () => {
    const PERSON: ToolActor = { principal: "user-jane", kind: "person", author: "Jane Doe" };
    const theirs = applyIn(
      base,
      [{ op: "replace_text", anchor: opens, expect: "here", replace: "today" }],
      "direct",
    );
    if (!theirs.ok) throw new Error(JSON.stringify(theirs.reason));
    const entries = [entry(1, "c1", ADD), entry(2, "c2", REPLY)];
    const out = rebase(theirs.next, base, entries, PERSON, ctxOf("tracked", OPEN_POLICY));
    expect(out.displaced.map((d) => [d.op, d.anchor, d.yours])).toEqual([
      [1, opens, "Which memo?"],
    ]);
    expect(out.entries.map((e) => e.state)).toEqual(["displaced", "live"]);
  });
});

describe("the effect guard", () => {
  it("catches a writer that puts the comment's markers on another block", () => {
    const r = applied(base, [ADD]);
    const id = r.effect.comments[0]?.id ?? "";
    const main = partText(r.next, "/word/document.xml") ?? "";
    const markers = new RegExp(
      `<w:commentRange(?:Start|End) w:id="${id}"/>|<w:r><w:commentReference w:id="${id}"/></w:r>`,
      "gu",
    );
    const moved = main
      .replace(markers, "")
      .replace(
        '<w:t xml:space="preserve">The last paragraph.</w:t></w:r>',
        (m) =>
          `${m}<w:commentRangeStart w:id="${id}"/><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`,
      );
    const planted = replaceParts(r.next.doc, [
      { part: "/word/document.xml" as never, text: moved },
    ]);
    if (!planted.ok) throw new Error(planted.refusal.detail);
    const last = anchorIn(base, "body", "The last paragraph");
    const diffs = verifyEffect(
      base,
      reopened({ doc: planted.doc, anchors: r.next.anchors }),
      r.effect,
    );
    expect(diffs.map((d) => [d.anchor, d.what])).toEqual(
      expect.arrayContaining([
        [opens, "changed_text_differs"],
        [last, "untouched_block_differs"],
      ]),
    );
    expect(verifyEffect(base, reopened(r.next), r.effect)).toEqual([]);
  });
});
