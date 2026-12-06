// Each of the 8 claim mismatches: a claim over a real draft that produces it, and the claim that does not.
import type { ClaimMismatch, TurnClaim, TurnLedger } from "@agentic-office/contracts";
import type { CallId, DraftRev } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { anchorOf, applied, open } from "../ops/ops.fixture.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { byAnchor, checkClaim, differences, shownStories, type ClaimDoc } from "./index.ts";

const base = open({
  body: [p(r("Fee is $4.95 a month.")), p(r("Appeals take 30 days."))].join(""),
});
const fee = anchorOf(base, "Fee is");
const days = anchorOf(base, "Appeals");
const draft = applied(base, [
  { op: "replace_text", anchor: fee, expect: "$4.95", replace: "$5.25" },
]).next;
const EMPTY: TurnLedger = {
  draft: 1 as DraftRev,
  landed: 1,
  reverted: 0,
  displaced: [],
  openRefusals: [],
  unknownCalls: [],
};
const REFUSAL = {
  call: "call-3" as CallId,
  tool: "doc.edit" as const,
  code: "expected_text_mismatch" as const,
  anchor: days,
  asked: '"40 days" → "45 days"',
};

function doc(ledger: TurnLedger = EMPTY): ClaimDoc {
  const now = byAnchor(shownStories(draft) ?? []);
  return {
    name: "doc.docx",
    file: "f",
    changed: differences(byAnchor(shownStories(base) ?? []), now).map((d) => ({
      anchor: d.anchor,
      now: d.after?.text ?? null,
    })),
    texts: new Map([...now].map(([a, b]) => [a, b.text])),
    ledger,
  };
}

type Change = { readonly anchor: string; readonly now: string; readonly summary: string };
type Gap = { readonly what: string; readonly why: string; readonly on: string };
const edited = (changes: readonly Change[], notDone: readonly Gap[] = []): TurnClaim => ({
  outcome: "edited",
  changes,
  notDone,
  unverified: [],
});
const RIGHT: readonly Change[] = [{ anchor: fee, now: "$5.25", summary: "raised" }];
const right = edited(RIGHT);

const cases: {
  readonly kind: ClaimMismatch["kind"];
  readonly planted: () => readonly ClaimMismatch[];
  readonly clean: () => readonly ClaimMismatch[];
}[] = [
  {
    kind: "changed_not_claimed",
    planted: () =>
      checkClaim({
        claim: edited([{ anchor: days, now: "30", summary: "" }]),
        docs: [doc()],
        searchedAbsent: false,
      }),
    clean: () => checkClaim({ claim: right, docs: [doc()], searchedAbsent: false }),
  },
  {
    kind: "claimed_not_changed",
    planted: () =>
      checkClaim({
        claim: edited([
          { anchor: fee, now: "$5.25", summary: "" },
          { anchor: days, now: "30", summary: "" },
        ]),
        docs: [doc()],
        searchedAbsent: false,
      }),
    clean: () =>
      checkClaim({
        claim: edited([{ anchor: `{${fee}}`, now: "$5.25", summary: "" }]),
        docs: [doc()],
        searchedAbsent: false,
      }),
  },
  {
    kind: "claimed_text_not_in_block",
    planted: () =>
      checkClaim({
        claim: edited([{ anchor: fee, now: "$9.99", summary: "" }]),
        docs: [doc()],
        searchedAbsent: false,
      }),
    clean: () => checkClaim({ claim: right, docs: [doc()], searchedAbsent: false }),
  },
  {
    kind: "outcome_contradicts_receipts",
    planted: () =>
      checkClaim({
        claim: { outcome: "no_change", why: "already_satisfied", notDone: [], unverified: [] },
        docs: [doc()],
        searchedAbsent: false,
      }),
    clean: () => checkClaim({ claim: right, docs: [doc()], searchedAbsent: false }),
  },
  {
    kind: "gap_not_disclosed",
    planted: () =>
      checkClaim({
        claim: right,
        docs: [doc({ ...EMPTY, openRefusals: [REFUSAL] })],
        searchedAbsent: false,
      }),
    clean: () =>
      checkClaim({
        claim: edited(RIGHT, [
          { what: "the appeal period", why: "the text was not found", on: `{${days}}` },
        ]),
        docs: [doc({ ...EMPTY, openRefusals: [REFUSAL] })],
        searchedAbsent: false,
      }),
  },
  {
    kind: "absence_without_search",
    planted: () =>
      checkClaim({
        claim: {
          outcome: "declined",
          why: "not_found",
          text: "There is no late fee.",
          notDone: [],
        },
        docs: [{ ...doc(), changed: [] }],
        searchedAbsent: false,
      }),
    clean: () =>
      checkClaim({
        claim: {
          outcome: "declined",
          why: "not_found",
          text: "There is no late fee.",
          notDone: [],
        },
        docs: [{ ...doc(), changed: [] }],
        searchedAbsent: true,
      }),
  },
  {
    kind: "unresolved_unknown",
    planted: () =>
      checkClaim({
        claim: right,
        docs: [doc({ ...EMPTY, unknownCalls: ["call-9" as CallId] })],
        searchedAbsent: false,
      }),
    clean: () =>
      checkClaim({
        claim: edited(RIGHT, [{ what: "an edit with no answer", why: "unknown", on: "call-9" }]),
        docs: [doc({ ...EMPTY, unknownCalls: ["call-9" as CallId] })],
        searchedAbsent: false,
      }),
  },
  {
    kind: "question_without_evidence",
    planted: () =>
      checkClaim({
        claim: {
          outcome: "asked",
          question: {
            text: "Which fee?",
            evidence: [{ anchor: days, quote: "late fee" }],
            options: ["a", "b"],
          },
          notDone: [],
        },
        docs: [{ ...doc(), changed: [] }],
        searchedAbsent: false,
      }),
    clean: () =>
      checkClaim({
        claim: {
          outcome: "asked",
          question: {
            text: "Which period?",
            evidence: [{ anchor: days, quote: "30 days" }],
            options: ["a", "b"],
          },
          notDone: [],
        },
        docs: [{ ...doc(), changed: [] }],
        searchedAbsent: false,
      }),
  },
];

describe("claim mismatch", () => {
  test.each(cases)(
    "claim mismatch $kind: its plant states it, and the right claim does not",
    ({ kind, planted, clean }) => {
      expect(planted().map((m) => m.kind)).toContain(kind);
      expect(clean().map((m) => m.kind)).not.toContain(kind);
    },
  );

  test.each(["asked", "no_change", "declined"] as const)(
    "a %s claim discloses an open refusal by listing it in notDone",
    (outcome) => {
      const gap = { what: "the appeal period", why: "refused", on: `{${days}}` };
      const claim = (notDone: readonly Gap[]): TurnClaim =>
        outcome === "asked"
          ? {
              outcome,
              question: {
                text: "Which period?",
                evidence: [{ anchor: days, quote: "30 days" }],
                options: ["a", "b"],
              },
              notDone,
            }
          : outcome === "no_change"
            ? { outcome, why: "already_satisfied", notDone, unverified: [] }
            : { outcome, why: "unsafe", text: "It cannot be done safely.", notDone };
      const docs = [{ ...doc({ ...EMPTY, openRefusals: [REFUSAL] }), changed: [] }];
      const kinds = (notDone: readonly Gap[]): string[] =>
        checkClaim({ claim: claim(notDone), docs, searchedAbsent: false }).map((m) => m.kind);
      expect(kinds([])).toEqual(["gap_not_disclosed"]);
      expect(kinds([gap])).toEqual([]);
    },
  );

  test("the cases cover all 8 kinds, and a claim that matches states none", () => {
    expect(new Set(cases.map((c) => c.kind)).size).toBe(8);
    expect(checkClaim({ claim: right, docs: [doc()], searchedAbsent: false })).toEqual([]);
  });
});
