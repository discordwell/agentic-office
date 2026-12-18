// The construct ops in the proposal's history: the same base and ops replay to the same bytes; reverting an op
// returns every part to its bytes before it; an op on a block the person changed is displaced, and an entry when the
// person changed its part; the effect guard catches a planted writer that puts a note
// reference in the next block, and a renumbered note is no finding.
import { describe, expect, it } from "vitest";
import type { DocState, ProposalEntry } from "@agentic-office/contracts";
import type { CallId, DocOp, OpId, PartName, ToolActor } from "@agentic-office/types";
import {
  anchorIn,
  applyIn,
  ctxOf,
  OPEN_POLICY,
  partText,
  reopened,
} from "../comments/stories.fixture.ts";
import { verifyEffect } from "../guard/index.ts";
import { packageParts, replaceParts, savePackage } from "../opc/index.ts";
import { rebase } from "../rebase/index.ts";
import { replay } from "../replay/index.ts";
import { CITE_NS, openTemplate, p, r } from "./template.fixture.ts";

const BODY =
  p(r("First rule applies.")) +
  p(r("Second rule applies."), '<w:r><w:footnoteReference w:id="1"/></w:r>') +
  p(
    r("Name: "),
    '<w:sdt><w:sdtPr><w:tag w:val="name"/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt>',
  ) +
  p(r("Last line."));
const base = openTemplate({ body: BODY, notes: true, styles: true, custom: CITE_NS });
const first = anchorIn(base, "body", "First rule");
const NOTE: DocOp = {
  op: "insert_note",
  anchor: first,
  expect: "First rule",
  kind: "fn",
  blocks: [{ text: "A new first note." }],
};
const LINK: DocOp = {
  op: "set_link",
  anchor: first,
  expect: "applies",
  target: { url: "https://example.gov/a" },
};
const CONTROL: DocOp = {
  op: "set_control",
  anchor: anchorIn(base, "body", "Last line"),
  expect: "Last line",
  control: { tag: "t" },
};
const ENTRY: DocOp = { op: "set_custom_xml", namespace: CITE_NS, key: "b-2", value: "v" };
const FILL: DocOp = { op: "fill_slot", by: "control", name: "name", text: "Edda" };
const OPS = [NOTE, LINK, CONTROL, ENTRY, FILL];

const entry = (
  op: number,
  source: DocOp,
  state: ProposalEntry["state"] = "live",
): ProposalEntry => ({
  op: op as OpId,
  call: `c${op}` as CallId,
  source,
  state,
  revisions: [],
});
const parts = (s: DocState): Map<string, string | null> =>
  new Map(packageParts(s.doc).map((x) => [x.name, x.xml?.text ?? null]));

function applied(state: DocState, ops: readonly DocOp[], firstOp = 1) {
  const out = applyIn(state, ops, "tracked", OPEN_POLICY, firstOp);
  if (!out.ok) throw new Error(JSON.stringify(out.reason));
  return out;
}

describe("replay and revert", () => {
  it("writes the same bytes from the same base and ops, one op per call or replayed", () => {
    let state = base;
    OPS.forEach((op, k) => (state = applied(state, [op], k + 1).next));
    let again = base;
    OPS.forEach((op, k) => (again = applied(again, [op], k + 1).next));
    expect(savePackage(again.doc)).toEqual(savePackage(state.doc));
    const replayed = replay(
      base,
      OPS.map((op, k) => entry(k + 1, op)),
      ctxOf("tracked", OPEN_POLICY),
    );
    expect(replayed.ok && savePackage(replayed.state.doc)).toEqual(savePackage(state.doc));
  });

  for (const [k, op] of OPS.entries())
    it(`reverting ${op.op} returns every part to its bytes before it`, () => {
      let before = base;
      OPS.slice(0, k).forEach((o, j) => (before = applied(before, [o], j + 1).next));
      expect(parts(applied(before, [op], k + 1).next)).not.toEqual(parts(before));
      const entries = OPS.slice(0, k + 1).map((o, j) =>
        entry(j + 1, o, j === k ? "reverted" : "live"),
      );
      const out = replay(base, entries, ctxOf("tracked", OPEN_POLICY));
      if (!out.ok) throw new Error(JSON.stringify(out.reason));
      expect(parts(out.state)).toEqual(parts(before));
    });
});

describe("rebase", () => {
  const PERSON: ToolActor = { principal: "user-jane", kind: "person", author: "Jane Doe" };
  it("displaces an op on a block the person changed, and an entry whose part the person changed", () => {
    const theirs = applyIn(
      base,
      [
        { op: "replace_text", anchor: first, expect: "applies", replace: "holds" },
        { op: "set_custom_xml", namespace: CITE_NS, key: "b-1", value: "theirs" },
      ],
      "direct",
    );
    if (!theirs.ok) throw new Error(JSON.stringify(theirs.reason));
    const out = rebase(
      theirs.next,
      base,
      OPS.map((op, k) => entry(k + 1, op)),
      PERSON,
      ctxOf("tracked", OPEN_POLICY),
    );
    expect(out.entries.map((e) => [e.source.op, e.state])).toEqual([
      ["insert_note", "displaced"],
      ["set_link", "displaced"],
      ["set_control", "live"],
      ["set_custom_xml", "displaced"],
      ["fill_slot", "live"],
    ]);
  });
});

describe("the effect guard", () => {
  it("catches a writer that puts the note's reference in the next block; a renumbered note is no finding", () => {
    const out = applied(base, [NOTE]);
    expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
    const main = partText(out.next, "/word/document.xml") ?? "";
    const ref =
      /<w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="\d+"\/><\/w:r><\/w:ins>/u.exec(
        main,
      )?.[0] ?? "";
    expect(ref).not.toBe("");
    const moved = main
      .replace(ref, "")
      .replace('<w:t xml:space="preserve">Second rule applies.</w:t></w:r>', (m) => `${m}${ref}`);
    const planted = replaceParts(out.next.doc, [
      { part: "/word/document.xml" as PartName, text: moved },
    ]);
    if (!planted.ok) throw new Error(planted.refusal.detail);
    const diffs = verifyEffect(
      base,
      reopened({ doc: planted.doc, anchors: out.next.anchors }),
      out.effect,
    );
    const second = anchorIn(base, "body", "Second rule");
    expect(diffs.map((d) => [d.anchor, d.what])).toEqual(
      expect.arrayContaining([
        [first, "changed_text_differs"],
        [second, "untouched_block_differs"],
      ]),
    );
  });
});
