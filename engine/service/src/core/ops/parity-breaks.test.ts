// The paragraph break in doc.edit, in the body, a table cell and a list. A split is one
// inserted paragraph mark, the first half's, and Reject gives the paragraph back; a join is the first paragraph's
// mark deleted, and Reject gives both back, Accept one paragraph, and direct mode one paragraph at once.
import type { DocState, OpEffect } from "@agentic-office/contracts";
import type { ChangeMode, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { byAnchor, checkDraft, differences, shownStories } from "../checks/index.ts";
import { checkHonesty } from "../checks/honesty.ts";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { newRevisions } from "../revisions/registry/index.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { PARAGRAPH_BREAK as BREAK } from "./diff.ts";
import { anchorOf, applied, open, STAMP, texts } from "./ops.fixture.ts";

const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
const item = (text: string): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${r(text)}</w:p>`;
const cell = (paras: string): string =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paras}</w:tc></w:tr></w:tbl>`;

/** Each place a paragraph sits, with one paragraph to split and two to join. */
const PLACES: readonly (readonly [string, (a: string, b: string | null) => DocState])[] = [
  ["the body", (a, b) => open({ body: p(r(a)) + (b === null ? "" : p(r(b))) + p(r("End.")) })],
  [
    "a table cell",
    (a, b) => open({ body: cell(p(r(a)) + (b === null ? "" : p(r(b)))) + p(r("End.")) }),
  ],
  [
    "a list",
    (a, b) =>
      open({ body: item(a) + (b === null ? "" : item(b)) + p(r("End.")), numbering: NUMBERING }),
  ],
];

const words = (s: DocState): string[] => texts(s).map((b) => b.text);
const listed = (s: DocState): (number | null)[] =>
  texts(s).map((b) => (b.list === null ? null : b.list.level));

describe("a paragraph break in new text splits the paragraph", () => {
  test("wherever it stands, with one inserted mark that Reject takes back", () => {
    for (const [_place, make] of PLACES) {
      const base = make("First part. Second part.", null);
      const op: DocOp = {
        op: "replace_text",
        anchor: anchorOf(base, "First part"),
        expect: "part. Second",
        replace: `part.${BREAK}Second`,
      };
      const out = applied(base, [op]);
      expect(words(out.next).slice(0, 2)).toEqual(["First part.", "Second part."]);
      const declared = texts(out.next).map((b) => ({ anchor: b.anchor, text: b.text }));
      const honesty = checkHonesty(base, out.next, {
        mode: "tracked",
        stamp: STAMP,
        limits: DEFAULT_LIMITS,
        declared,
        parts: [],
        decisions: [],
        comments: [],
      });
      expect(honesty.statements).toEqual([]);
      const own = newRevisions(base.doc, out.next.doc);
      expect(own.filter((e) => e.kind === "para_mark_insertion").length).toBe(1);
      expect(own.filter((e) => e.kind === "insertion").length).toBe(0);
      expect(listed(out.next).slice(0, 2)).toEqual([listed(base)[0], listed(base)[0]]);
      expect(
        words(
          rejectRevisions(
            out.next,
            own.map((e) => e.key),
          ),
        ),
      ).toEqual(words(base));
    }
  });
});

/** The hard checks of a draft, with what the receipts declare as the session declares it: each block that differs. */
function hardChecks(base: DocState, draft: DocState, parts: OpEffect["parts"], mode: ChangeMode) {
  const declared = differences(
    byAnchor(shownStories(base) ?? []),
    byAnchor(shownStories(draft) ?? []),
  ).map((d) => ({ anchor: d.anchor, text: d.after?.text ?? null }));
  const ctx = { mode, stamp: STAMP, limits: DEFAULT_LIMITS, declared, parts, decisions: [] };
  return checkDraft(base, draft, [], { ...ctx, comments: [] }).flatMap((c) => c.statements);
}

describe("a paragraph break left out of new text joins two paragraphs", () => {
  test("wherever they stand, as one deleted mark that Reject takes back", () => {
    for (const [_place, make] of PLACES) {
      const base = make("First part.", "Second part.");
      const joins = [
        [`part.${BREAK}Second`, "part. Second", "First part. Second part."],
        [`part.${BREAK}`, "part.", "First part.Second part."],
      ] as const;
      for (const [expected, replace, joined] of joins) {
        const op: DocOp = {
          op: "replace_text",
          anchor: anchorOf(base, "First part"),
          expect: expected,
          replace,
        };
        const out = applied(base, [op]);
        expect(hardChecks(base, out.next, out.effect.parts, "tracked")).toEqual([]);
        const own = newRevisions(base.doc, out.next.doc);
        expect(own.filter((e) => e.kind === "para_mark_deletion").length).toBe(1);
        expect(own.filter((e) => e.kind === "deletion").length).toBe(0);
        const keys = own.map((e) => e.key);
        expect(words(rejectRevisions(out.next, keys))).toEqual(words(base));
        expect(listed(rejectRevisions(out.next, keys))).toEqual(listed(base));
        expect(words(acceptRevisions(out.next, keys))).toEqual([joined, "End."]);
      }
    }
  });
});

