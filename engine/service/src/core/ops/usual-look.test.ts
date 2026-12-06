// A new paragraph takes the look its style's paragraphs usually carry: their most common direct indent, spacing
// and alignment and their runs' font, colour and size, the nearest above on a tie; never a neighbour's own look where
// it differs, nor numbering, keeps, breaks or tab stops. A list item still joins its list.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, mainXml, open } from "./ops.fixture.ts";

/** A body style as the public document's SP-Sgl Sp Para: a first-line indent and Courier. */
const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:basedOn w:val="Normal"/>' +
  '<w:pPr><w:ind w:firstLine="576"/></w:pPr><w:rPr><w:rFonts w:ascii="Courier" w:hAnsi="Courier"/></w:rPr></w:style>';
const TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>';
const body = (pPr: string, text: string, rPr = TNR): string =>
  p(`<w:pPr><w:pStyle w:val="Body"/>${pPr}</w:pPr>`, r(text, rPr));

const insertAfter = (s: DocState, words: string, text: string, like?: string) =>
  applied(s, [
    {
      op: "insert_blocks",
      where: "after",
      anchor: anchorOf(s, words),
      blocks: [{ text, ...(like === undefined ? {} : { like: anchorOf(s, like) }) }],
    },
  ]);
const paragraphWith = (s: DocState, words: string): string =>
  [...mainXml(s).matchAll(/<w:p>.*?<\/w:p>/gsu)].map((m) => m[0]).find((x) => x.includes(words)) ??
  "";

describe("a new paragraph's usual look", () => {
  test("after a neighbour whose own indent differs: the indent and font most of its style's paragraphs carry", () => {
    const s = open({
      styles: STYLES,
      body: [
        body('<w:ind w:firstLine="0"/>', "One."),
        body('<w:ind w:firstLine="0"/>', "Two."),
        body('<w:ind w:right="-90" w:firstLine="0"/>', "Three."),
      ].join(""),
    });
    const out = insertAfter(s, "Three.", "New.");
    const made = paragraphWith(out.next, "New.");
    expect({
      indent: /<w:ind [^>]*\/>/u.exec(made)?.[0],
      font: made.includes('w:ascii="Times New Roman"'),
      note: out.notes.find((n) => n.note === "style_inherited"),
    }).toEqual({
      indent: '<w:ind w:firstLine="0"/>',
      font: true,
      note: {
        note: "style_inherited",
        style: "Body",
        from: anchorOf(s, "Three."),
        look: ["Times New Roman", "first line 0 pt"],
      },
    });
  });

  test("a tie goes to the nearest paragraph of the style above", () => {
    const s = open({
      styles: STYLES,
      body: [
        body('<w:ind w:firstLine="0"/>', "Flush."),
        body('<w:ind w:left="720"/>', "Indented."),
        p(r("Between.")),
      ].join(""),
    });
    const out = insertAfter(s, "Between.", "New.", "Flush.");
    expect(/<w:ind [^>]*\/>/u.exec(paragraphWith(out.next, "New."))?.[0]).toBe(
      '<w:ind w:left="720"/>',
    );
  });

  test("never the style's paragraphs' keeps, breaks, tab stops or borders", () => {
    const own =
      '<w:keepNext/><w:pageBreakBefore/><w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>' +
      '<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:spacing w:after="0"/>';
    const s = open({
      styles: STYLES,
      body: [body(own, "One."), body(own, "Two."), p(r("End."))].join(""),
    });
    const made = paragraphWith(insertAfter(s, "Two.", "New.").next, "New.");
    expect({
      kept: /<w:keepNext|<w:pageBreakBefore|<w:pBdr|<w:tabs/u.test(made),
      spacing: /<w:spacing [^>]*\/>/u.exec(made)?.[0],
    }).toEqual({ kept: false, spacing: '<w:spacing w:after="0"/>' });
  });
});
