// doc.format in a package that lacks what the format needs: the styles part and the numbering part are made for it.
import type { CheckContext, DocState } from "@agentic-office/contracts";
import type { DocOp, PartName } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkDraft, storyPrints } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS, mainDocumentPart } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, open, reopen, STAMP, texts } from "./ops.fixture.ts";

const ctx = (state: DocState): CheckContext => ({
  mode: "tracked",
  stamp: STAMP,
  limits: DEFAULT_LIMITS,
  declared: texts(state).map((b) => ({ anchor: b.anchor, text: b.text })),
  parts: [mainDocumentPart(state.doc), "/word/numbering.xml" as PartName],
  decisions: [],
  comments: [],
});
const keys = (s: DocState) => revisionsOf(s.doc).entries.map((e) => e.key);
const prints = (s: DocState) =>
  storyPrints(s).map((x) => x.prints.map((y) => `${y.what}:${y.text}`));
const block = (s: DocState, words: string) => texts(s).find((b) => b.text.startsWith(words));

/**
 * Applies ops in tracked mode: the guard silent, honesty silent, and Reject All gives the base's paragraphs back. In
 * direct mode the same ops leave no revision.
 */
function tracked(b: DocState, ops: readonly DocOp[]): DocState {
  expect(revisionsOf(applied(b, ops, "direct").next.doc).entries).toEqual([]);
  const out = applied(b, ops);
  const next = reopen(out.next);
  expect(verifyEffect(b, next, out.effect)).toEqual([]);
  const failing = checkDraft(b, next, [], { ...ctx(next), parts: out.effect.parts }).flatMap((x) =>
    x.state === "fail" ? x.statements.map((s) => s.kind) : [],
  );
  expect(failing).toEqual([]);
  expect(prints(rejectRevisions(next, keys(next)))).toEqual(prints(b));
  return next;
}

describe("Word parity of doc.format", () => {
  test("a package with no styles part and no numbering part gains each for a built-in style and a new list", () => {
    const b = open({ body: [p(r("Scope of the notice")), p(r("Lots under 5,000."))].join("") });
    const next = tracked(b, [
      { op: "set_style", anchor: anchorOf(b, "Scope"), style: "Heading 3" },
      { op: "set_list", anchor: anchorOf(b, "Lots under"), kind: "number" },
    ]);
    expect([block(next, "Scope")?.style, block(next, "Lots under")?.list?.label]).toEqual([
      "Heading 3",
      "1.",
    ]);
  });
});
