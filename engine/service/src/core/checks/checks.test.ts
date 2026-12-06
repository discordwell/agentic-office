// Each of the 14 check statement kinds: a planted draft that produces it, and a clean draft that does not. A plant is
// a hand-written defect in the draft, or, for the round trip, a faulty save's bytes.
import type {
  CheckContext,
  CheckResult,
  CheckStatement,
  DocState,
} from "@agentic-office/contracts";
import type { AnchorId, DraftRev, PartName } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { DEFAULT_LIMITS, mainDocumentPart, replaceParts, savePackage } from "../opc/index.ts";
import { applyOps } from "../ops/apply.ts";
import { anchorOf, applied, context, mainXml, open, STAMP } from "../ops/ops.fixture.ts";
import { docx, p, r } from "../wml/docx.fixture.ts";
import { checkClaim, checkDraft, checkPackage, checkRoundTrip, claimsResult } from "./index.ts";

const foreign = `<w:ins w:id="7" w:author="Priya Raman" w:date="2026-11-02T10:31:00Z">${r("the first ")}</w:ins>`;
const BODY = [
  p(r("Fee is $4.95 a month.")),
  p(r("The hearing is on "), foreign, r("Monday.")),
  p(r("Last line.")),
].join("");
const STYLES = `<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`;

const base = open({ body: BODY, styles: STYLES });
const fee = anchorOf(base, "Fee is");
const edit = applied(base, [
  { op: "replace_text", anchor: fee, expect: "$4.95", replace: "$5.25" },
]);
const clean = edit.next;
const declared = [{ anchor: fee, text: "Fee is $5.25 a month." }];
const MAIN = mainDocumentPart(base.doc);

function ctx(over: Partial<CheckContext> = {}): CheckContext {
  return {
    mode: "tracked",
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared,
    parts: [MAIN],
    decisions: [],
    comments: [],
    ...over,
  };
}

/** The draft with its main part's XML rewritten; its anchors still fit, since no block comes or goes. */
function planted(state: DocState, edit: (xml: string) => string, part: PartName = MAIN): DocState {
  const r2 = replaceParts(state.doc, [{ part, text: edit(part === MAIN ? mainXml(state) : "") }]);
  if (!r2.ok) throw new Error(r2.refusal.detail);
  return { doc: r2.doc, anchors: state.anchors };
}

const kinds = (results: readonly CheckResult[]): string[] => [
  ...new Set(results.flatMap((x) => x.statements.map((s: CheckStatement) => s.kind))),
];

const plants: {
  readonly kind: CheckStatement["kind"];
  readonly results: () => readonly CheckResult[];
}[] = [
  {
    kind: "package.part_not_well_formed",
    results: () => [
      checkPackage(
        base,
        clean,
        docx({ body: "<w:p><w:r><w:t>broken</w:r></w:p>" }),
        DEFAULT_LIMITS,
      ),
    ],
  },
  {
    kind: "package.duplicate_id",
    results: () =>
      checkDraft(
        base,
        planted(clean, (x) =>
          x.replace(
            "Last line.",
            `Last</w:t></w:r><w:ins w:id="900" w:author="${STAMP.author}" w:date="${STAMP.date}"/><w:ins w:id="900" w:author="${STAMP.author}" w:date="${STAMP.date}"/><w:r><w:t> line.`,
          ),
        ),
        [],
        ctx(),
      ),
  },
  {
    kind: "package.broken_relationship",
    results: () =>
      checkDraft(
        base,
        planted(clean, (x) =>
          x.replace(
            '<w:r><w:t xml:space="preserve">Last line.</w:t></w:r>',
            `<w:hyperlink r:id="rNope"><w:r><w:t xml:space="preserve">Last line.</w:t></w:r></w:hyperlink>`,
          ),
        ),
        [],
        ctx(),
      ),
  },
  {
    kind: "package.marker_unclosed",
    results: () =>
      checkDraft(
        base,
        planted(clean, (x) =>
          x.replace(
            '<w:r><w:t xml:space="preserve">Last line.',
            `<w:bookmarkStart w:id="77" w:name="open"/><w:r><w:t xml:space="preserve">Last line.`,
          ),
        ),
        [],
        ctx(),
      ),
  },
  {
    kind: "honesty.reject_differs",
    results: () =>
      checkDraft(
        base,
        planted(clean, (x) => x.replace(">Fee is ", ">Cost is ")),
        [],
        ctx({ declared: [{ anchor: fee, text: "Cost is $5.25 a month." }] }),
      ),
  },
  {
    kind: "honesty.accept_differs",
    results: () =>
      checkDraft(
        base,
        clean,
        [],
        ctx({ declared: [{ anchor: fee, text: "Fee is $9.99 a month." }] }),
      ),
  },
  {
    kind: "honesty.foreign_revision_changed",
    results: () =>
      checkDraft(
        base,
        planted(clean, (x) => x.replace('w:author="Priya Raman"', 'w:author="Someone Else"')),
        [],
        ctx(),
      ),
  },
  {
    kind: "scope.unreceipted_change",
    results: () => checkDraft(base, clean, [], ctx({ declared: [] })),
  },
  {
    kind: "scope.part_rewritten",
    results: () => {
      const styles = "/word/styles.xml" as PartName;
      const r2 = replaceParts(clean.doc, [
        {
          part: styles,
          text: savedStyles(
            `${STYLES}<w:style w:type="paragraph" w:styleId="Extra"><w:name w:val="Extra"/></w:style>`,
          ),
        },
      ]);
      if (!r2.ok) throw new Error(r2.refusal.detail);
      return checkDraft(base, { doc: r2.doc, anchors: clean.anchors }, [], ctx());
    },
  },
  {
    kind: "honesty.wrong_author",
    results: () => {
      const other = applyOps(
        base,
        {
          base: 0 as DraftRev,
          ops: [{ op: "replace_text", anchor: fee, expect: "$4.95", replace: "$5.25" }],
        },
        { ...context("tracked"), stamp: { ...STAMP, author: "Another agent" } },
      );
      if (!other.ok) throw new Error(other.reason.code);
      return checkDraft(base, other.next, [], ctx());
    },
  },
  {
    kind: "round_trip.anchor_lost",
    results: () => [
      checkRoundTrip(
        clean,
        savePackage(planted(clean, (x) => x.replace("Last line.", "Lost line.")).doc),
        DEFAULT_LIMITS,
      ),
    ],
  },
  {
    kind: "round_trip.revision_lost",
    results: () => [checkRoundTrip(clean, savePackage(base.doc), DEFAULT_LIMITS)],
  },
  {
    kind: "claims.mismatch",
    results: () => [
      claimsResult(
        checkClaim({
          claim: { outcome: "no_change", why: "already_satisfied", notDone: [], unverified: [] },
          docs: [claimDoc()],
          searchedAbsent: false,
        }),
        1,
      ),
    ],
  },
  { kind: "claims.missing", results: () => [claimsResult("missing", 1)] },
];

function savedStyles(inner: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:styles>`;
}

function claimDoc() {
  return {
    name: "doc.docx",
    file: "f",
    changed: [{ anchor: fee, now: "Fee is $5.25 a month." }],
    texts: new Map<AnchorId, string>([[fee, "Fee is $5.25 a month."]]),
    ledger: {
      draft: 1 as DraftRev,
      landed: 1,
      reverted: 0,
      displaced: [],
      openRefusals: [],
      unknownCalls: [],
    },
  };
}

describe("statement kind", () => {
  test("a clean draft states nothing", () => {
    const results = [
      ...checkDraft(base, clean, [], ctx()),
      claimsResult(
        checkClaim({
          claim: {
            outcome: "edited",
            changes: [{ anchor: fee, now: "$5.25", summary: "" }],
            notDone: [],
            unverified: [],
          },
          docs: [claimDoc()],
          searchedAbsent: false,
        }),
        1,
      ),
      claimsResult("missing", 0),
    ];
    expect(kinds(results)).toEqual([]);
    expect(results.every((x) => x.state !== "fail")).toBe(true);
  });

  test.each(plants)("statement kind $kind comes from its plant", ({ kind, results }) => {
    const out = results();
    expect(kinds(out)).toContain(kind);
    expect(out.some((x) => x.state === "fail")).toBe(true);
  });

  test("the plants cover all 14 kinds", () => {
    expect(new Set(plants.map((x) => x.kind)).size).toBe(14);
  });
});

describe("a tracked draft", () => {
  test("with an untracked edit fails honesty.reject_differs", () => {
    const untracked = applied(
      base,
      [{ op: "replace_text", anchor: fee, expect: "$4.95", replace: "$5.25" }],
      "direct",
    ).next;
    const honesty = checkDraft(base, untracked, [], ctx()).find((x) => x.check === "honesty");
    expect(honesty?.state).toBe("fail");
    expect(honesty?.statements.map((s) => s.kind)).toContain("honesty.reject_differs");
  });
});
