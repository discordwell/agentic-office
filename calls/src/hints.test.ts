// What shows only at a click, under the mouse or read out: read has it on its line, and check names it.
import { expect, test } from "vitest";
import { check, read, type Hint } from "./index.ts";
import { book } from "./testing/book.ts";
import { harbour, withPart } from "./testing/deck.ts";
import { over, related } from "./testing/over.ts";
import { link, para, picture, replaced, run, table, word } from "./testing/word.ts";

/** Each hint with the text of its line, as read has them, and the kinds that check names with a line for each. */
async function told(file: Uint8Array): Promise<readonly [read: readonly (readonly [Hint["what"], string, string])[], check: readonly (readonly [string, string])[]]> {
  const [r, c] = [await read(file), await check(file)];
  if (!r.ok || !c.ok) throw new Error("the file does not read");
  return [
    r.lines.flatMap((l) => (l.hints ?? []).map((h) => [h.what, h.text, l.text.trim()] as const)),
    c.holds.flatMap((h) => (h.kind === "hint" && h.lines.length === 1 ? [[h.what, h.text] as const] : [])),
  ];
}

test("a letter's link, table and picture say what they show nobody at once", async () => {
  const file = replaced(word(para(link("rId70", run("Write to us"))) + table([["Gig"]]) + para(picture), { image: "Quay", links: { rId70: "https://yard.example/" } }), "/word/document.xml", (xml) =>
    xml.replace('<w:hyperlink r:id="rId70"', '$& w:tooltip="Ask for Ann"').replace("<w:tblPr>", '<w:tblPr><w:tblCaption w:val="Boats"/><w:tblDescription w:val="What Marlow has &amp; owes"/>').replace(/<wp:docPr /u, '$&title="The quay" '),
  );
  const [lines, held] = await told(file);
  expect(lines.map(([what, text]) => [what, text])).toEqual([["link", "Ask for Ann"], ["alt_title", "Boats"], ["alt", "What Marlow has & owes"], ["alt_title", "The quay"]]);
  expect(lines.map(([, , line]) => /Write to us|table|picture/u.exec(line)?.[0])).toEqual(["Write to us", "table", "table", "picture"]);
  expect(held).toEqual(lines.map(([what, text]) => [what, text]));
});

test("so do a link on a slide, a cell with a rule and a box on a sheet", async () => {
  const deck = withPart(harbour(), "/ppt/slides/slide3.xml", (xml) => xml.replace(/<p:cNvPr id="(\d+)" name="Source"[^>]*\/?>/u, '<p:cNvPr id="$1" name="Source"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" tooltip="As Marlow has it"/></p:cNvPr>').replace("</p:cNvPr></p:cNvPr>", "</p:cNvPr>"));
  const [on, held] = await told(deck);
  expect([on.map(([what, text, line]) => [what, text, line.endsWith("Counted at the gate")]), held]).toEqual([[["link", "As Marlow has it", true]], [["link", "As Marlow has it"]]]);

  const ruled = book([{ name: "Hires", rows: [["Boat", "Who"], ["Gig", null]], after: '<dataValidations count="1"><dataValidation type="list" showInputMessage="1" promptTitle="Who" prompt="Marlow or Lowe" sqref="B2"><formula1>"Marlow,Lowe"</formula1></dataValidation></dataValidations><drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/>' }]);
  const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const box = `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="900000" cy="400000"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box 1" descr="Paid by Marlow"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`;
  const file = over(ruled, {
    "/xl/drawings/drawing1.xml": box,
    "/xl/worksheets/_rels/sheet1.xml.rels": related('<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'),
    "/[Content_Types].xml": (xml) => xml.replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'),
  });
  const [rows, names] = await told(file);
  expect(rows.map(([what, text, line]) => [what, text, line.startsWith("validation B2")])).toEqual([["alt", "Paid by Marlow", false], ["cell", "Who", true], ["cell", "Marlow or Lowe", true]]);
  expect(names.toSorted()).toEqual([["alt", "Paid by Marlow"], ["cell", "Marlow or Lowe"], ["cell", "Who"]]);
});
