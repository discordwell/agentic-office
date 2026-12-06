// Edits Word allows, each written in Word's own form: inside another author's change, over atoms, comments and
// paragraph breaks, and on the turn's own words.
import type { ApplyContext, DocState } from "@agentic-office/contracts";
import type { DocOp, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { byAnchor, checkDraft, differences, shownStories } from "../checks/index.ts";
import {
  anchorIn,
  applyIn,
  openStories,
  partText,
  reopened,
  STAMP,
  storiesDocx,
  textsOf,
} from "../comments/stories.fixture.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { newRevisions, revisionsOf } from "../revisions/registry/index.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applyNumbered } from "./apply.ts";
import { PARAGRAPH_BREAK } from "./diff.ts";
import { anchorOf, applied, context, mainXml, open, texts } from "./ops.fixture.ts";

const PRIYA = 'w:author="Priya Raman" w:date="2026-11-02T10:31:00Z"';
const theirs = `<w:ins w:id="7" ${PRIYA}>${r("within 24 hours")}</w:ins>`;
const ownKeys = (base: DocState, after: DocState) =>
  newRevisions(base.doc, after.doc).map((e) => e.key);
const field = (instr: string, result: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

describe("edits in Word's form", () => {
  test("an edit inside another author's pending insertion is written, our deletion inside their insertion", () => {
    const base = open({ body: p(r("Report "), theirs, r(" each day.")) });
    const op: DocOp = {
      op: "replace_text",
      anchor: anchorOf(base, "Report"),
      expect: "within 24 hours",
      replace: "within hours",
    };
    const xml = mainXml(applied(base, [op]).next);
    expect(xml).toMatch(
      /<w:ins w:id="7" [^>]*>.*<w:del [^>]*>.*<w:delText xml:space="preserve">24 /u,
    );
  });

  test("a replacement that leaves out a whole atom deletes it, and Reject brings it back", () => {
    const base = open({ body: p(r("See page "), field("PAGE", "4"), r(" now.")) });
    const op: DocOp = {
      op: "replace_text",
      anchor: anchorOf(base, "See page"),
      expect: 'page ⟦field PAGE: "4"⟧ now',
      replace: "page now",
    };
    const after = applied(base, [op]).next;
    expect(texts(after)[0]?.text).toBe("See page now.");
    expect(mainXml(after)).toMatch(/<w:del [^>]*><w:r><w:fldChar w:fldCharType="begin"\/>/u);
    expect(texts(rejectRevisions(after, ownKeys(base, after)))[0]?.text).toBe(texts(base)[0]?.text);
  });

  test("a paragraph with a comment on it is deleted, its reference run deleted and its range kept", () => {
    const base = openStories(storiesDocx({ thread: true }));
    const thread = anchorIn(base, "body", "Clinics shall report");
    const out = applyIn(base, [
      { op: "delete_blocks", targets: [{ anchor: thread, expect: "Clinics" }] },
    ]);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
    const xml = partText(out.next, "/word/document.xml") ?? "";
    expect(xml).toMatch(/<w:del [^>]*><w:r><w:commentReference w:id="1"\/><\/w:r><\/w:del>/u);
    expect(xml).toContain('<w:commentRangeStart w:id="1"/>');
    expect(textsOf(out.next, "body").some((b) => b.text.startsWith("Clinics"))).toBe(false);
  });

  test.each(["direct", "tracked"] as const)(
    "S8: a comment wholly on a deleted paragraph goes with it, in %s mode at once or on Accept",
    (mode) => {
      const base = openStories(storiesDocx({ thread: true }));
      const thread = anchorIn(base, "body", "Clinics shall report");
      const out = applyIn(
        base,
        [{ op: "delete_blocks", targets: [{ anchor: thread, expect: "Clinics" }] }],
        mode,
      );
      if (!out.ok) throw new Error(JSON.stringify(out.reason));
      expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
      const declared = differences(
        byAnchor(shownStories(base) ?? []),
        byAnchor(shownStories(out.next) ?? []),
      ).map((d) => ({ anchor: d.anchor, text: d.after?.text ?? null }));
      const ctx = { mode, stamp: STAMP, limits: DEFAULT_LIMITS, declared, decisions: [] };
      const checks = checkDraft(base, out.next, [], {
        ...ctx,
        parts: out.effect.parts,
        comments: [],
      });
      expect(checks.flatMap((c) => c.statements)).toEqual([]);
      const after =
        mode === "direct" ? out.next : acceptRevisions(out.next, ownKeys(base, out.next));
      const parts = ["comments", "commentsExtended", "commentsIds"].map(
        (name) => partText(after, `/word/${name}.xml`) ?? "",
      );
      expect(parts.join("")).not.toMatch(/w:id="[12]"|1A2B3C0[12]/u);
      expect(textsOf(after, "cmt")).toEqual([]);
    },
  );

  test("a paragraph break in new text splits the paragraph with one inserted mark", () => {
    const base = open({ body: p(r("First part. Second part.")) });
    const op: DocOp = {
      op: "replace_text",
      anchor: anchorOf(base, "First"),
      expect: "part. Second",
      replace: `part.${PARAGRAPH_BREAK}Second`,
    };
    const after = applied(base, [op]).next;
    expect(texts(after).map((b) => b.text)).toEqual(["First part.", "Second part."]);
    const marks = revisionsOf(after.doc).entries.filter((e) => e.kind === "para_mark_insertion");
    expect(marks.length).toBe(1);
    expect(texts(rejectRevisions(after, ownKeys(base, after))).map((b) => b.text)).toEqual([
      "First part. Second part.",
    ]);
  });

  test("words of the turn's own insertion that a later call cuts are dropped, not struck through", () => {
    const base = open({ body: p(r("The fee is due.")) });
    const anchor = anchorOf(base, "The fee");
    const first = applied(base, [
      { op: "replace_text", anchor, expect: "fee is", replace: "fee surely is" },
    ]).next;
    const second = applied(first, [
      { op: "replace_text", anchor, expect: "surely is", replace: "is" },
    ]).next;
    expect(texts(second)[0]?.text).toBe("The fee is due.");
    expect(mainXml(second)).not.toContain("surely");
  });

  test("accept all decides another author's section property change", () => {
    const change = `<w:sectPrChange w:id="9" ${PRIYA}><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:sectPrChange>`;
    const base = open({
      body:
        p(r("Section one.")) +
        `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>${change}</w:sectPr></w:pPr></w:p>` +
        p(r("Section two.")),
    });
    const ctx: ApplyContext = {
      ...context("tracked", 9),
      stamp: { author: "Sam Ortiz", date: "2026-11-24T09:00:00Z" },
    };
    const review: DocOp = { op: "review_revisions", choice: "accept", select: { by: "all" } };
    const out = applyNumbered(base, [{ op: review, id: 9 as OpId }], ctx).outcome;
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(mainXml(out.next)).not.toContain("sectPrChange");
    expect(mainXml(out.next)).toContain('<w:pgSz w:w="12240" w:h="15840"/>');
  });

  test("a comment may start inside another author's insertion, which is split at its edge", () => {
    const base = openStories(storiesDocx({ body: p(r("Report "), theirs, r(" each day.")) }));
    const report = anchorIn(base, "body", "Report");
    const out = applyIn(base, [
      { op: "add_comment", anchor: report, expect: "24 hours each", text: "Why?" },
    ]);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
    const xml = partText(out.next, "/word/document.xml") ?? "";
    expect(xml).toMatch(
      new RegExp(
        `<w:ins w:id="7" ${PRIYA}>${r("within ")}</w:ins><w:commentRangeStart w:id="\\d+"/><w:ins w:id="(?!7")\\d+" ${PRIYA}>${r("24 hours")}</w:ins>`,
        "u",
      ),
    );
    expect(revisionsOf(out.next.doc).byKey.get("rev:7" as never)?.text).toBe("within 24 hours");
  });
});
