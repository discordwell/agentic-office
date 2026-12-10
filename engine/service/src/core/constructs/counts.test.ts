// The change card counts each construct write: notes, links, controls, fills and entries, once per
// write, in tracked mode as in direct mode.
import { describe, expect, it } from "vitest";
import type { ApplyOutcome, ConstructCounts, DocState } from "@agentic-office/contracts";
import type { DocOp, DraftRev } from "@agentic-office/types";
import { anchorIn, applyIn, OPEN_POLICY } from "../comments/stories.fixture.ts";
import { buildChangeCard } from "../card/index.ts";
import { CITE_NS, openTemplate } from "./template.fixture.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

const NONE: ConstructCounts = { notes: 0, links: 0, controls: 0, fills: 0, entries: 0 };
const LEDGER = {
  draft: 1 as DraftRev,
  landed: 1,
  reverted: 0,
  displaced: [],
  openRefusals: [],
  unknownCalls: [],
};
const rule = (s: DocState) => anchorIn(s, "body", "Clinics shall report");

const CASES: [string, (s: DocState) => DocOp[], Partial<ConstructCounts>][] = [
  [
    "a control fill",
    () => [{ op: "fill_slot", by: "control", name: "client", text: "Edda Thornvale" }],
    { fills: 1 },
  ],
  [
    "a merge field fill",
    () => [{ op: "fill_slot", by: "merge_field", name: "FirstName", text: "Ivy" }],
    { fills: 1 },
  ],
  [
    "a block control fill",
    () => [{ op: "fill_slot", by: "control", name: "summary", blocks: [{ text: "One line." }] }],
    { fills: 1 },
  ],
  [
    "a {{name}} tag filled, as doc.fill sends it",
    (s) => [
      {
        op: "replace_text",
        anchor: anchorIn(s, "body", "Amount due"),
        expect: "{{amount}}",
        replace: "$5.00",
        exact: true,
      },
    ],
    { fills: 1 },
  ],
  [
    "a footnote",
    (s) => [
      {
        op: "insert_note",
        anchor: rule(s),
        expect: "24 hours",
        kind: "fn",
        blocks: [{ text: "Code § 1." }],
      },
    ],
    { notes: 1 },
  ],
  [
    "a link",
    (s) => [
      {
        op: "set_link",
        anchor: rule(s),
        expect: "Class A",
        target: { url: "https://example.gov/a" },
      },
    ],
    { links: 1 },
  ],
  [
    "a control",
    (s) => [{ op: "set_control", anchor: rule(s), expect: "Class A", control: { tag: "t" } }],
    { controls: 1 },
  ],
  [
    "an entry",
    () => [{ op: "set_custom_xml", namespace: CITE_NS, key: "b-2", value: "v" }],
    { entries: 1 },
  ],
];

describe("the card's construct counts", () => {
  const base = openTemplate({ styles: true, notes: true, custom: CITE_NS });
  for (const [name, make, want] of CASES)
    for (const mode of ["tracked", "direct"] as const)
      it(`counts ${name} once in ${mode} mode`, () => {
        const out = ok(applyIn(base, make(base), mode, OPEN_POLICY));
        const card = buildChangeCard(base, out.next, "template.docx", LEDGER, 0, mode);
        expect(card.constructs).toEqual({ ...NONE, ...want });
      });
});
