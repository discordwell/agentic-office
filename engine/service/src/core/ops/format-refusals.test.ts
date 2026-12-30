// Another author's pending change under a format, refused where the format would rewrite it; the package's bytes after the
// refused call equal its bytes before.
import type { ApplyOutcome, DocState, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp, RevisionKey } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { newRevisions, revisionsOf } from "../revisions/registry/index.ts";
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
});
