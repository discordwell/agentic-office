// A new table fits the document it joins, not one with no borders, in another font than the text around it, past
// both margins, or in equal columns that wrap needlessly. A table made by doc.insert takes
// the style the document's tables use, else visible borders; the cell style of the document's tables; the text
// width; and column widths from its words, or as stated. A paragraph that joins a list takes the list's indent.
import { describe, expect, it } from "vitest";
import type { DocOp } from "@agentic-office/types";
import { r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, mainXml, open } from "./ops.fixture.ts";

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="TableText"><w:name w:val="Table Text"/></w:style>' +
  '<w:style w:type="table" w:styleId="GridTable1Light"><w:name w:val="Grid Table 1 Light"/>' +
  '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>';
const body = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr>${r(text)}</w:p>`;
const cell = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="TableText"/></w:pPr>${r(text)}</w:p>`;
const STYLED_TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="GridTable1Light"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>' +
  `<w:tr><w:tc>${cell("Who")}</w:tc><w:tc>${cell("What")}</w:tc></w:tr></w:tbl>`;
const SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440"/></w:sectPr>';
const ROWS = [
  ["Who responds", "What they submit", "How often"],
  ["State departments", "An annual report on every program the department runs", "Yearly"],
];

function tableAfter(text: string, parts: { body: string; styles?: string }, extra = {}): string {
  const s = open(parts);
  const op: DocOp = {
    op: "insert_blocks",
    where: "after",
    anchor: anchorOf(s, text),
    blocks: [{ rows: ROWS, ...extra }],
  };
  const xml = mainXml(applied(s, [op]).next);
  const from = xml.indexOf("<w:tbl>", xml.indexOf(text));
  return xml.slice(from, xml.indexOf("</w:tbl>", from));
}
const widthsOf = (tbl: string): number[] =>
  [...tbl.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => Number(m[1]));

describe("a new table fits the document", () => {
  it("takes the table style the document's tables use, and their cells' style in its cells", () => {
    const tbl = tableAfter("The summary follows.", {
      body: body("The summary follows.") + STYLED_TABLE + body("After.") + SECT,
      styles: STYLES,
    });
    expect(tbl).toContain('<w:tblStyle w:val="GridTable1Light"/>');
    expect(tbl).toContain('<w:pStyle w:val="TableText"/>');
    expect(tbl).not.toContain('<w:pStyle w:val="BodyText"/>');
  });

  it("in a document with no table style, has visible borders", () => {
    const tbl = tableAfter("The summary follows.", {
      body: body("The summary follows.") + SECT,
      styles: STYLES,
    });
    expect(tbl).not.toContain("<w:tblStyle");
    expect(tbl).toMatch(/<w:tblBorders><w:top w:val="single"/u);
  });

  it("fills the text width, with columns sized to their words or as stated", () => {
    const parts = { body: body("The summary follows.") + SECT, styles: STYLES };
    const sized = widthsOf(tableAfter("The summary follows.", parts));
    expect(sized.reduce((a, b) => a + b, 0)).toBe(12240 - 2 * 1440);
    expect(sized[1]).toBeGreaterThan(sized[0] ?? 0);
    expect(sized[0]).toBeGreaterThan(sized[2] ?? 0);
    const stated = widthsOf(tableAfter("The summary follows.", parts, { widths: [1, 2, 1] }));
    expect(stated).toEqual([2340, 4680, 2340]);
  });

  it("takes a table style the insert names, and refuses one the document lacks", () => {
    const parts = { body: body("The summary follows.") + SECT, styles: STYLES };
    const named = tableAfter("The summary follows.", parts, { tableStyle: "Grid Table 1 Light" });
    expect(named).toContain('<w:tblStyle w:val="GridTable1Light"/>');
    expect(() => tableAfter("The summary follows.", parts, { tableStyle: "No Such" })).toThrow(
      /style_not_found/u,
    );
  });
});

describe("a paragraph that joins a list", () => {
  it("drops its own indent, so the list's items line up", () => {
    const numbering =
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>' +
      '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
    const s = open({
      body:
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        `${r("Lift with your knees.")}</w:p>` +
        `<w:p><w:pPr><w:ind w:left="1440"/></w:pPr>${r("Ask for help with heavy boxes.")}</w:p>`,
      numbering,
    });
    const op: DocOp = {
      op: "set_list",
      anchor: anchorOf(s, "Ask for help"),
      like: anchorOf(s, "Lift with"),
    };
    const xml = mainXml(applied(s, [op]).next);
    const para = xml.slice(xml.indexOf("<w:p>", xml.indexOf("Lift with")));
    const props = para.slice(0, para.indexOf("<w:pPrChange"));
    expect(props).toContain('<w:numId w:val="1"/>');
    expect(props).not.toContain("<w:ind ");
  });
});
