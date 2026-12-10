// Each refusal of doc.format that it shares with doc.edit, typed, and the package's bytes after the refused call equal
// its bytes before; and another author's pending change under a format, refused where the format would rewrite it and
// written over where it would not.
import type { ApplyOutcome, DocState, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp, RevisionKey } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { newRevisions, revisionsOf } from "../revisions/registry/index.ts";
import {
  anchorIn,
  applyIn,
  blocksOf,
  DEFAULT_POLICY,
  openStories,
  storiesDocx,
} from "../comments/stories.fixture.ts";
import { savePackage } from "../opc/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, apply, open } from "./ops.fixture.ts";

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>';
const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
const TALIA = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';
const of = (body: string): DocState => open({ body, styles: STYLES, numbering: NUMBERING });

/** The reason a call was refused, after proving it changed none of the package's bytes. */
function refusal(b: DocState, call: (b: DocState) => ApplyOutcome): RefusalReason {
  const before = savePackage(b.doc);
  const out = call(b);
  expect(savePackage(b.doc)).toEqual(before);
  if (out.ok) throw new Error("applied, not refused");
  return out.reason;
}
const refused = (b: DocState, ops: readonly DocOp[]): RefusalReason =>
  refusal(b, (s) => apply(s, ops));
const style = (anchor: AnchorId): DocOp => ({ op: "set_style", anchor, style: "Heading2" });
const bold = (anchor: AnchorId, expect?: string): DocOp => ({
  op: "format_runs",
  anchor,
  bold: true,
  ...(expect === undefined ? {} : { expect }),
});

describe("doc.format refuses as doc.edit does", () => {
  const b = of(p(r("The clinic shall report the case to the board.")) + p(r("Closing words.")));
  const clinic = anchorOf(b, "The clinic");

  test("anchor_not_found for an anchor the document never issued", () => {
    expect(refused(b, [style("zz9zzz" as AnchorId)])).toMatchObject({
      code: "anchor_not_found",
      fate: { fate: "never_issued" },
    });
  });

  test("expected_text_mismatch for a span the block does not hold", () => {
    expect(refused(b, [bold(clinic, "weekly")])).toMatchObject({
      code: "expected_text_mismatch",
      anchor: clinic,
    });
  });

  test("ambiguous_occurrence for a span the block holds twice, with no occurrence", () => {
    expect(refused(b, [bold(clinic, "the")])).toMatchObject({
      code: "ambiguous_occurrence",
      anchor: clinic,
    });
  });

  test("opaque_target for a block content control", () => {
    const sdt = `<w:sdt><w:sdtPr><w:tag w:val="terms"/></w:sdtPr><w:sdtContent>${p(r("Inside."))}</w:sdtContent></w:sdt>`;
    const s = of(sdt + p(r("After.")));
    const opaque = blocksOf(s, "body").find((x) => x.kind === "opaque")?.anchor;
    expect(opaque).toBeDefined();
    expect(refused(s, [style(opaque as AnchorId)])).toMatchObject({
      code: "opaque_target",
      construct: "control.block",
    });
  });

  test("protected_part for a header or footer the policy protects, read_only_scope for a comment", () => {
    const s = openStories(storiesDocx({ thread: true }));
    const under = (ops: readonly DocOp[]) => (x: DocState) =>
      applyIn(x, ops, "tracked", DEFAULT_POLICY);
    expect(refusal(s, under([style(anchorIn(s, "hdr1", "Clinic"))]))).toMatchObject({
      code: "protected_part",
      part: "header",
    });
    expect(refusal(s, under([bold(anchorIn(s, "ftr1", "Page"))]))).toMatchObject({
      code: "protected_part",
      part: "footer",
    });
    expect(refusal(s, under([bold(anchorIn(s, "cmt", "Check against"))]))).toMatchObject({
      code: "read_only_scope",
      scope: "cmt",
    });
  });

  test("unsafe_revision_shape for a revision with no author, and for a span that crosses a move", () => {
    const nameless = `<w:ins w:id="5" w:date="2026-11-02T10:31:00Z">${r(" added")}</w:ins>`;
    const s = of(p(r("Kept"), nameless));
    expect(refused(s, [style(anchorOf(s, "Kept"))])).toMatchObject({
      code: "unsafe_revision_shape",
      shape: "revision_without_author",
    });
    const from = `<w:moveFromRangeStart w:id="7" w:name="m1" ${TALIA}/><w:moveFrom w:id="8" ${TALIA}>${r("moved words")}</w:moveFrom><w:moveFromRangeEnd w:id="7"/>`;
    const to = `<w:moveToRangeStart w:id="10" w:name="m1" ${TALIA}/><w:moveTo w:id="11" ${TALIA}>${r("moved words")}</w:moveTo><w:moveToRangeEnd w:id="10"/>`;
    const m = of(p(r("Before "), from, r(" after.")) + p(r("Here are "), to, r(" now.")));
    expect(refused(m, [bold(anchorOf(m, "Here are"), "are moved")])).toMatchObject({
      code: "unsafe_revision_shape",
      shape: "span_crosses_move",
    });
  });
});

describe("another author's insertion or deletion under a format is written over", () => {
  /** Whether the format is written as ours, and their change as the registry reads it before and after. */
  function writes(s: DocState, ops: readonly DocOp[], key: string): unknown[] {
    const out = apply(s, ops);
    if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
    const was = revisionsOf(s.doc).byKey.get(key as RevisionKey);
    const now = revisionsOf(out.next.doc).byKey.get(key as RevisionKey);
    return [
      newRevisions(s.doc, out.next.doc).length > 0,
      now?.author,
      now?.kind,
      now?.text,
      was?.text,
    ];
  }
  const kept = (text: string, kind = "insertion"): unknown[] => [
    true,
    "Talia Ferro",
    kind,
    text,
    text,
  ];

  test("their inserted paragraph mark, for a style and for run formatting", () => {
    const s = of(p(`<w:pPr><w:rPr><w:ins w:id="3" ${TALIA}/></w:rPr></w:pPr>`, r("Split here.")));
    const a = anchorOf(s, "Split here");
    expect(writes(s, [style(a)], "rev:3")).toEqual(kept("", "para_mark_insertion"));
    expect(writes(s, [bold(a)], "rev:3")).toEqual(kept("", "para_mark_insertion"));
  });

  test("their deleted paragraph mark", () => {
    const s = of(
      p(`<w:pPr><w:rPr><w:del w:id="3" ${TALIA}/></w:rPr></w:pPr>`, r("Joined ")) +
        p(r("to the next.")),
    );
    expect(writes(s, [style(anchorOf(s, "Joined"))], "rev:3")).toEqual(
      kept("", "para_mark_deletion"),
    );
  });

  test("text they inserted or deleted inside the span", () => {
    const ins = of(
      p(r("Report "), `<w:ins w:id="4" ${TALIA}>${r("within a day")}</w:ins>`, r(" now.")),
    );
    expect(writes(ins, [bold(anchorOf(ins, "Report"), "within a day now")], "rev:4")).toEqual(
      kept("within a day"),
    );
    const del = of(
      p(
        r("Report "),
        `<w:del w:id="4" ${TALIA}><w:r><w:delText>at once</w:delText></w:r></w:del>`,
        r("now."),
      ),
    );
    expect(writes(del, [bold(anchorOf(del, "Report"), "Report now")], "rev:4")).toEqual(
      kept("at once", "deletion"),
    );
  });
});

describe("another author's property change under a format is overlaps_foreign_revision", () => {
  const FOREIGN = { code: "overlaps_foreign_revision", revision: { author: "Talia Ferro" } };

  test("their paragraph property change, for a style and for a list", () => {
    const change = `<w:pPrChange w:id="4" ${TALIA}><w:pPr/></w:pPrChange>`;
    const s = of(
      p(`<w:pPr><w:pStyle w:val="Heading2"/>${change}</w:pPr>`, r("Styled by them.")) +
        p(r("Other.")),
    );
    const a = anchorOf(s, "Styled by them");
    expect(refused(s, [{ op: "set_style", anchor: a, style: "Normal" }])).toMatchObject(FOREIGN);
    expect(refused(s, [{ op: "set_list", anchor: a, remove: true }])).toMatchObject(FOREIGN);
  });

  test("their numbering insertion, for a list and for a style", () => {
    const numPr = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins w:id="5" ${TALIA}/></w:numPr>`;
    const s = of(p(`<w:pPr>${numPr}</w:pPr>`, r("Listed by them.")));
    const a = anchorOf(s, "Listed by them");
    expect(refused(s, [{ op: "set_list", anchor: a, remove: true }])).toMatchObject(FOREIGN);
    expect(refused(s, [style(a)])).toMatchObject(FOREIGN);
  });
});
