// The construct ops in the proposal's history: an op on a block the person changed is displaced, and one on another block
// is not.
import { describe, expect, it } from "vitest";
import type { ProposalEntry } from "@agentic-office/contracts";
import type { CallId, DocOp, OpId, ToolActor } from "@agentic-office/types";
import { anchorIn, applyIn, ctxOf, OPEN_POLICY } from "../comments/stories.fixture.ts";
import { rebase } from "../rebase/index.ts";
import { openTemplate, p, r } from "./template.fixture.ts";

const BODY =
  p(r("First rule applies.")) +
  p(r("Second rule applies."), '<w:r><w:footnoteReference w:id="1"/></w:r>') +
  p(
    r("Name: "),
    '<w:sdt><w:sdtPr><w:tag w:val="name"/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt>',
  ) +
  p(r("Last line."));
const base = openTemplate({ body: BODY, notes: true, styles: true });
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
const FILL: DocOp = { op: "fill_slot", by: "control", name: "name", text: "Edda" };
const OPS = [NOTE, LINK, FILL];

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

describe("rebase", () => {
  const PERSON: ToolActor = { principal: "user-jane", kind: "person", author: "Jane Doe" };
  it("displaces an op on a block the person changed, and no other", () => {
    const theirs = applyIn(
      base,
      [{ op: "replace_text", anchor: first, expect: "applies", replace: "holds" }],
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
      ["fill_slot", "live"],
    ]);
  });
});

