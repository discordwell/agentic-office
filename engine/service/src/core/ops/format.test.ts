// doc.format's three operations on hand-written packages: each is a formatting revision that the projection shows
// as if accepted, that rejecting takes back to the base's properties with honesty silent, and that direct mode
// writes accepted; and each refusal writes nothing.
import type { CheckContext, DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { checkDraft, storyPrints } from "../checks/index.ts";
import { DEFAULT_LIMITS, mainDocumentPart, savePackage } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { acceptRevisions, maxPackageId, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, apply, applied, mainXml, open, reopen, STAMP, texts } from "./ops.fixture.ts";
import { verifyEffect } from "../guard/index.ts";

const STYLES =
  '<w:latentStyles><w:lsdException w:name="TOC Heading"/></w:latentStyles>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/></w:style>' +
  '<w:style w:type="character" w:styleId="Emphasis"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>';
const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>' +
  '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%2)"/></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
const item = (text: string, ilvl = 0): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr></w:pPr>${r(text)}</w:p>`;
const field =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const BODY = [
  `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr>${r("Scope of the notice")}</w:p>`,
  p(r("The clinic shall report every case within a day.")),
  item("first"),
  item("second"),
  p(r("not yet listed")),
  item("third"),
  p(r("Bold "), r("and italic", "<w:i/>"), r(" words.")),
  p(r("Page "), field, r(" of the notice.")),
  p(r("Already ", "<w:b/>"), r("plain")),
].join("");
const base = (): DocState => open({ body: BODY, styles: STYLES, numbering: NUMBERING });

const ctx = (state: DocState): CheckContext => ({
  mode: "tracked",
  stamp: STAMP,
  limits: DEFAULT_LIMITS,
  declared: texts(state).map((b) => ({ anchor: b.anchor, text: b.text })),
  parts: [mainDocumentPart(state.doc)],
  decisions: [],
  comments: [],
});
const keys = (s: DocState) => revisionsOf(s.doc).entries.map((e) => e.key);
const failing = (b: DocState, d: DocState): string[] =>
  checkDraft(b, d, [], ctx(d))
    .filter((x) => x.state === "fail")
    .flatMap((x) => x.statements.map((s) => s.kind));
const block = (s: DocState, a: AnchorId) => texts(s).find((b) => b.anchor === a);

/** Each story's canonical prints, without the token indexes a split run moves. */
const prints = (s: DocState) =>
  storyPrints(s).map((x) => x.prints.map((y) => `${y.what}:${y.text}`));

/**
 * Applies ops in tracked mode and proves the write's rules: the guard and the checks silent, and rejecting the turn's
 * revisions gives the base's paragraphs, runs and properties (honesty's canonical prints, which join runs a write
 * split).
 */
function tracked(b: DocState, ops: readonly DocOp[]): DocState {
  const out = applied(b, ops);
  const next = reopen(out.next);
  expect(verifyEffect(b, next, out.effect)).toEqual([]);
  expect(failing(b, next)).toEqual([]);
  const rejected = rejectRevisions(next, keys(next));
  expect(prints(rejected)).toEqual(prints(b));
  return next;
}

describe("set_style", () => {
  test("the block shows the new style; rejecting gives the base's properties, accepting the style", () => {
    const b = base();
    const a = anchorOf(b, "The clinic");
    const next = tracked(b, [{ op: "set_style", anchor: a, style: "[Heading 2]" }]);
    expect([block(next, a)?.style, block(next, a)?.kind]).toEqual(["Heading 2", "heading"]);
    expect(mainXml(next)).toContain("w:pPrChange");
    const accepted = acceptRevisions(next, keys(next));
    expect(block(accepted, a)?.style).toBe("Heading 2");
    expect(mainXml(accepted)).not.toContain("w:pPrChange");
  });

  test("clear removes the direct paragraph properties, and rejecting restores them", () => {
    const b = base();
    const a = anchorOf(b, "Scope of");
    const next = tracked(b, [{ op: "set_style", anchor: a, style: "BodyText", clear: true }]);
    const accepted = mainXml(acceptRevisions(next, keys(next)));
    expect(accepted).not.toContain('w:jc w:val="center"');
    expect(accepted).toContain('<w:pStyle w:val="BodyText"/>');
  });

  test("direct mode writes the style accepted", () => {
    const b = base();
    const a = anchorOf(b, "The clinic");
    const out = applied(b, [{ op: "set_style", anchor: a, style: "Body Text" }], "direct");
    expect(revisionsOf(out.next.doc).entries).toEqual([]);
    expect(block(out.next, a)?.style).toBe("Body Text");
  });
});

describe("set_list", () => {
  const labels = (s: DocState): (string | null)[] =>
    texts(s).flatMap((b) => (b.list === null ? [] : [b.list.label]));

  test("joining a list is a w:pPrChange that records the properties before, and renumbers the list", () => {
    const b = base();
    const like = anchorOf(b, "first");
    const next = tracked(b, [{ op: "set_list", anchor: anchorOf(b, "not yet listed"), like }]);
    expect(labels(b)).toEqual(["1.", "2.", "3."]);
    expect(labels(next)).toEqual(["1.", "2.", "3.", "4."]);
    expect(mainXml(next)).toMatch(
      /<w:pPr><w:numPr><w:ilvl w:val="0"\/><w:numId w:val="1"\/><\/w:numPr><w:pPrChange [^>]*><w:pPr\/><\/w:pPrChange><\/w:pPr>/,
    );
    expect(labels(rejectRevisions(next, keys(next)))).toEqual(labels(b));
  });

  test("numbering another tool tracked as a w:numPr with a w:ins is read numbered, accepted and rejected", () => {
    const theirs = '<w:ins w:id="41" w:author="Orla Penhale" w:date="2026-11-30T09:00:00Z"/>';
    const listed = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>${theirs}</w:numPr></w:pPr>${r("fourth")}</w:p>`;
    const b = open({ body: BODY + listed, styles: STYLES, numbering: NUMBERING });
    expect(labels(b)).toEqual(["1.", "2.", "3.", "4."]);
    const accepted = acceptRevisions(b, keys(b));
    expect([labels(accepted), mainXml(accepted).includes(theirs)]).toEqual([
      ["1.", "2.", "3.", "4."],
      false,
    ]);
    expect(labels(rejectRevisions(b, keys(b)))).toEqual(["1.", "2.", "3."]);
  });

  test("changing a level and removing an item recompute every label of the list", () => {
    const b = base();
    const level = tracked(b, [{ op: "set_list", anchor: anchorOf(b, "second"), level: 1 }]);
    expect(labels(level)).toEqual(["1.", "(a)", "2."]);
    const removed = tracked(b, [{ op: "set_list", anchor: anchorOf(b, "second"), remove: true }]);
    expect(labels(removed)).toEqual(["1.", "2."]);
  });

  test("a like that is no list item, and a level the list lacks, are invalid input", () => {
    const b = base();
    const a = anchorOf(b, "not yet listed");
    const r1 = apply(b, [{ op: "set_list", anchor: a, like: anchorOf(b, "The clinic") }]);
    expect(r1).toMatchObject({
      ok: false,
      reason: { code: "invalid_input", issues: [{ path: "ops[0].like" }] },
    });
    const r2 = apply(b, [{ op: "set_list", anchor: a, like: anchorOf(b, "first"), level: 5 }]);
    expect(r2).toMatchObject({
      ok: false,
      reason: { code: "invalid_input", issues: [{ path: "ops[0].level" }] },
    });
  });
});

describe("format_runs", () => {
  const marks = (s: DocState, a: AnchorId) =>
    block(s, a)?.inline.flatMap((t) => (t.t === "text" ? [[t.text, t.marks.join("")]] : []));

  test("bold on three words in the middle of a run splits the run and leaves the rest as it was", () => {
    const b = base();
    const a = anchorOf(b, "The clinic");
    const next = tracked(b, [
      { op: "format_runs", anchor: a, expect: "report every case", bold: true },
    ]);
    expect(block(next, a)?.text).toBe(block(b, a)?.text);
    expect(marks(next, a)).toEqual([
      ["The clinic shall ", ""],
      ["report every case", "b"],
      [" within a day.", ""],
    ]);
  });

  test("a span across two runs, a character style, and clear", () => {
    const b = base();
    const a = anchorOf(b, "Bold and");
    const across = tracked(b, [
      { op: "format_runs", anchor: a, expect: "Bold and", underline: true },
    ]);
    expect(marks(across, a)).toEqual([
      ["Bold ", "u"],
      ["and", "iu"],
      [" italic", "i"],
      [" words.", ""],
    ]);
    const styled = tracked(b, [
      { op: "format_runs", anchor: a, expect: "words", characterStyle: "Emphasis" },
    ]);
    expect(marks(styled, a)?.at(-2)).toEqual(["words", "i"]);
    const cleared = tracked(b, [{ op: "format_runs", anchor: a, clear: true }]);
    expect(marks(cleared, a)).toEqual([["Bold and italic words.", ""]]);
  });

  test("a span holding a field formats the field's runs as well, as Word's format does", () => {
    const b = base();
    const a = anchorOf(b, "Page");
    const out = applied(b, [{ op: "format_runs", anchor: a, italic: true }]);
    expect(out.notes).toEqual([]);
    const next = tracked(b, [{ op: "format_runs", anchor: a, italic: true }]);
    expect(mainXml(next)).toMatch(
      /<w:i\/><w:rPrChange [^>]*><w:rPr\/><\/w:rPrChange><\/w:rPr><w:t>4</,
    );
  });

  test("a span that already has the format is no_change already_formatted", () => {
    const b = base();
    const a = anchorOf(b, "Already");
    expect(
      apply(b, [{ op: "format_runs", anchor: a, expect: "Already", bold: true }]),
    ).toMatchObject({
      ok: false,
      reason: { code: "no_change", why: "already_formatted" },
    });
  });
});

describe("refusals write nothing", () => {
  test("style_not_found says whether the name is latent, and offers defined styles", () => {
    const b = base();
    const a = anchorOf(b, "The clinic");
    const latent = apply(b, [{ op: "set_style", anchor: a, style: "TOC Heading" }]);
    expect(latent).toMatchObject({
      ok: false,
      reason: { code: "style_not_found", latent: true, type: "paragraph" },
    });
    const unknown = apply(b, [{ op: "set_style", anchor: a, style: "Memo Title" }]);
    expect(unknown).toMatchObject({
      ok: false,
      reason: { code: "style_not_found", latent: false },
    });
    const ids =
      !unknown.ok && unknown.reason.code === "style_not_found"
        ? unknown.reason.candidates.map((c) => c.id).sort()
        : [];
    expect(ids).toEqual(["BodyText", "Heading2", "Normal"]);
  });

  test("another author's pending format change on the target is overlaps_foreign_revision", () => {
    const pending = `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>theirs</w:t></w:r></w:p>`;
    const b = open({ body: pending, styles: STYLES });
    const a = anchorOf(b, "theirs");
    expect(apply(b, [{ op: "format_runs", anchor: a, italic: true }])).toMatchObject({
      ok: false,
      reason: { code: "overlaps_foreign_revision" },
    });
  });

  test("a format beside a text change of its block is batch_overlap", () => {
    const b = base();
    const a = anchorOf(b, "The clinic");
    expect(
      apply(b, [
        { op: "replace_text", anchor: a, expect: "day", replace: "week" },
        { op: "set_style", anchor: a, style: "BodyText" },
      ]),
    ).toMatchObject({ ok: false, reason: { code: "batch_overlap" } });
  });
});

describe("the write properties hold with format ops", () => {
  const ops = (b: DocState): DocOp[] => [
    { op: "set_style", anchor: anchorOf(b, "The clinic"), style: "BodyText" },
    { op: "set_list", anchor: anchorOf(b, "not yet listed"), like: anchorOf(b, "first") },
    { op: "format_runs", anchor: anchorOf(b, "Bold and"), expect: "and italic", bold: true },
  ];

  test("the same base and batch give the same bytes", () => {
    const b = base();
    const once = savePackage(applied(b, ops(b)).next.doc);
    expect(savePackage(applied(b, ops(b)).next.doc)).toEqual(once);
  });

  test("direct mode gives the bytes of tracked mode with the batch's revisions accepted", () => {
    const b = base();
    const tracked = applied(b, ops(b));
    const accepted = acceptRevisions(tracked.next, tracked.effect.revisions);
    expect(savePackage(applied(b, ops(b), "direct").next.doc)).toEqual(savePackage(accepted.doc));
  });

  test("every new revision id is above every id in the package", () => {
    const b = base();
    const floor = maxPackageId(b.doc);
    const ids = applied(b, ops(b)).effect.revisions.map((k) => Number(k.slice(4)));
    expect(ids.length).toBeGreaterThan(0);
    for (const id of ids) expect(id).toBeGreaterThan(floor);
  });

  test("the guard catches a writer that formats the block after the one it declares", () => {
    const b = base();
    const declared = anchorOf(b, "The clinic");
    const out = applied(b, [{ op: "set_style", anchor: anchorOf(b, "first"), style: "BodyText" }]);
    const planted = {
      ...out.effect,
      formatted: out.effect.formatted.map((f) => ({
        ...f,
        anchor: declared,
        text: block(b, declared)?.text ?? "",
      })),
    };
    expect(verifyEffect(b, reopen(out.next), planted).map((d) => d.what)).toEqual(
      expect.arrayContaining(["untouched_block_differs", "changed_text_differs"]),
    );
  });
});
