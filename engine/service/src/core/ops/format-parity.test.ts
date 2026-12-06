// doc.format and set_control where Word allows them, each case through applyOps, as the neighbouring tests call
// it. A definition Word does not track is written directly; the paragraph's change is
// tracked, and rejecting it gives the base's paragraphs back.
import type { CheckContext, DocState } from "@agentic-office/contracts";
import type { DocOp, PartName } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkDraft, storyPrints } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS, mainDocumentPart, packagePart } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, apply, applied, mainXml, open, reopen, STAMP, texts } from "./ops.fixture.ts";

const STYLES =
  '<w:latentStyles><w:lsdException w:name="heading 3" w:uiPriority="9" w:qFormat="1"/></w:latentStyles>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>' +
  '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>';
const FIELD =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1 April 2027</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const NOTE_REF =
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
const FOOTNOTES =
  '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' +
  `${r(" The ordinance.")}</w:p></w:footnote>`;
const LOCKED =
  '<w:sdt><w:sdtPr><w:tag w:val="caseno"/><w:id w:val="7"/><w:lock w:val="sdtLocked"/></w:sdtPr>' +
  `<w:sdtContent>${r("0000")}</w:sdtContent></w:sdt>`;
const BODY = [
  p(r("Scope of the notice")),
  p(r("Lots under 5,000 square feet pay the base fee.")),
  p(r("Larger lots pay more.")),
  p(r("The fee starts on "), FIELD, r(" by ordinance"), NOTE_REF, r(".")),
  p(r("Case number: "), LOCKED, r(".")),
].join("");
const base = (): DocState => open({ body: BODY, styles: STYLES, footnotes: FOOTNOTES });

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
const partText = (s: DocState, name: string): string => packagePart(s.doc, name)?.xml?.text ?? "";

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
  test("a list made where none exists writes its definition untracked and tracks the paragraph's change", () => {
    const b = base();
    const number = (words: string): DocOp => ({
      op: "set_list",
      anchor: anchorOf(b, words),
      kind: "number",
    });
    const next = tracked(b, [number("Lots under"), number("Larger lots")]);
    expect([
      block(next, "Lots under")?.list?.label,
      block(next, "Larger lots")?.list?.label,
    ]).toEqual(["1.", "2."]);
    expect(partText(next, "/word/numbering.xml")).toMatch(/<w:num w:numId="\d+">/);
    // A Normal paragraph takes List Paragraph with its numbers, as Word's button gives it, recorded whole.
    expect(mainXml(next)).toMatch(/<w:pStyle w:val="ListParagraph"\/><w:numPr>.*<w:pPrChange /);
    const bullet = tracked(b, [{ op: "set_list", anchor: anchorOf(b, "Scope"), kind: "bullet" }]);
    expect(block(bullet, "Scope")?.list?.label).toBe("•");
  });

  test("a built-in style the document has not used yet is added untracked and applied", () => {
    const b = base();
    const next = tracked(b, [
      { op: "set_style", anchor: anchorOf(b, "Scope"), style: "Heading 3" },
    ]);
    expect([block(next, "Scope")?.style, block(next, "Scope")?.kind]).toEqual([
      "Heading 3",
      "heading",
    ]);
    expect(partText(next, "/word/styles.xml")).toMatch(
      /<w:style w:type="paragraph" w:styleId="Heading3">/,
    );
    expect(mainXml(next)).toContain("w:pPrChange");
  });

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

  test("a run format reaches a field's result and a note's reference", () => {
    const b = base();
    const next = tracked(b, [
      { op: "format_runs", anchor: anchorOf(b, "The fee starts"), bold: true },
    ]);
    const xml = mainXml(next);
    expect(xml).toMatch(
      /<w:rPr><w:b\/><w:rPrChange [^>]*><w:rPr\/><\/w:rPrChange><\/w:rPr><w:t>1 April 2027/,
    );
    expect(xml).toMatch(
      /<w:rStyle w:val="FootnoteReference"\/><w:b\/><w:rPrChange[^>]*>.*<w:footnoteReference/,
    );
  });

  test("a control locked against deletion may be retagged, and still not unwrapped", () => {
    const b = base();
    const a = anchorOf(b, "Case number");
    const retag: DocOp = {
      op: "set_control",
      anchor: a,
      expect: '⟦control "0000"⟧',
      control: { tag: "case" },
    };
    expect(mainXml(applied(b, [retag]).next)).toContain('<w:tag w:val="case"/>');
    const unwrap: DocOp = {
      op: "set_control",
      anchor: a,
      expect: '⟦control "0000"⟧',
      control: null,
    };
    expect(apply(b, [unwrap])).toMatchObject({
      ok: false,
      reason: { code: "protected_part", part: "locked_control" },
    });
  });
});
