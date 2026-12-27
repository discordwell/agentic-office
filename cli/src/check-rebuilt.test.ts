// ao check on a file that a script wrote again from an empty document, against the file as it was: the look it lost as
// a whole, in one line.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { editStyles, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** What ao check says of `now` against `old`, a line a finding. */
async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const ASKED = "Where nobody asked for that, make the changes in a copy of the file as it was, or set each as it was.";

describe("ao check on a file written again from an empty document", () => {
  it("names a Word file's paper, margins, typeface and bare tables in one line, and the typeface only where the file is not the one that was changed", async () => {
    const file = (made: string, face: string, size: number, lines: string): string => {
      const row = (...cells: string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c, "Terms")}</w:tc>`).join("")}</w:tr>`;
      const rents = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${lines}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Plot", "Rent")}${row("North", "£240 a year")}</w:tbl>`;
      const at = wordFile("Lettings.docx", para("The orchard is let by the season to one grower.", "Terms") + rents + para("The gate is locked at dusk.", "Terms"), undefined, "Lettings");
      withStyles(at, `<w:style w:type="paragraph" w:styleId="Terms"><w:name w:val="Terms"/><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${size * 2}"/></w:rPr></w:style>`);
      editStyles(at, (xml) => xml.replace("</cp:", `<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/">${made}</dcterms:created></cp:`), "/docProps/core.xml");
      return at;
    };
    const lined = '<w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders>';
    const old = file("2025-03-02T09:14:00Z", "Georgia", 10.5, lined);
    const bare = `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="nil"/>`).join("")}</w:tblBorders>`;
    const again = file("2026-12-22T17:30:00Z", "Calibri", 11, bare);
    editStyles(again, (xml) => xml.replace('w:w="11906" w:h="16838"', 'w:w="12240" w:h="15840"').replace('w:right="1440"', 'w:right="1800"').replace('w:left="1440"', 'w:left="1800"'), "/word/document.xml");
    expect(await findings(again, old)).toEqual([
      `- the file: its look as a whole is another now: Letter pages (A4 before), margins of 2.5/3.2/2.5/3.2 cm from the top round (2.5 before), text in Calibri 11 (Georgia 10.5 before), no lines in its table (there before). ${ASKED}`,
    ]);
    expect(await findings(file("2026-12-22T17:30:00Z", "Calibri", 11, lined), old)).toEqual([expect.stringContaining("text in Calibri 11 (Georgia 10.5 before)")]);
    expect((await findings(file("2025-03-02T09:14:00Z", "Calibri", 11, lined), old)).join()).not.toContain("as a whole");
    // Lines taken off the table where it stands are a wish; a table made again without them is none.
    const plain = file("2025-03-02T09:14:00Z", "Georgia", 10.5, bare);
    expect(await findings(plain, old)).toEqual([]);
    editStyles(plain, (xml) => xml.replaceAll('w:gridCol w:w="3000"', 'w:gridCol w:w="4513"'), "/word/document.xml");
    expect(await findings(plain, old)).toEqual([expect.stringContaining("no lines in its table (there before)")]);
  });

  it("says nothing of Letter paper in a file whose words were marked as American English with it", async () => {
    const file = (tag: string, paper: string): string => {
      const at = wordFile("Lettings.docx", para("The orchard is let by the season to one grower.") + para("The gate is locked at dusk."), undefined, "Lettings");
      editStyles(at, (xml) => xml.replaceAll(/(<w:lang [^>]*w:val=")[^"]*"/gu, `$1${tag}"`));
      editStyles(at, (xml) => xml.replace(/w:w="11906" w:h="16838"/u, paper), "/word/document.xml");
      return at;
    };
    const [a4, letter] = ['w:w="11906" w:h="16838"', 'w:w="12240" w:h="15840"'];
    expect(await findings(file("en-US", letter), file("en-GB", a4))).toEqual([]);
    expect(await findings(file("en-GB", letter), file("en-GB", a4))).toEqual([expect.stringContaining("Letter pages (A4 before)")]);
  });

  it("reads a language written with an underscore, and says nothing of a mark that names none", async () => {
    const file = (tag: string, paper = ""): string => {
      const at = wordFile("Lettings.docx", para("The orchard is let by the season to one grower.") + para("The gate is locked at dusk."), undefined, "Lettings");
      editStyles(at, (xml) => xml.replaceAll(/(<w:lang [^>]*w:val=")[^"]*"/gu, `$1${tag}"`));
      if (paper !== "") editStyles(at, (xml) => xml.replace(/w:w="11906" w:h="16838"/u, paper), "/word/document.xml");
      return at;
    };
    const [letter, look] = ['w:w="12240" w:h="15840"', "its look as a whole is another now: Letter pages (A4 before)"];
    expect(await findings(file("de_DE", letter), file("en_GB"))).toEqual([expect.stringContaining(`${look}, words marked as German (English before).`)]);
    expect(await findings(file("x-none", letter), file("en_GB"))).toEqual([expect.stringContaining(`${look}. `)]);
    expect(await findings(file("en-GB", letter), file("en_GB"))).toEqual([expect.stringContaining(`${look}. `)]);
  });

  it("says nothing of headings that are plain and a table that lost its lines where both went into the cells of a table, beside their translation", async () => {
    const cell = (inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inside}</w:tc>`;
    const table = (grid: number, borders: string, rows: readonly string[]): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="${2 * grid}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="${grid}"/><w:gridCol w:w="${grid}"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;
    const lined = '<w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/>';
    const rents = (...rows: [string, string][]): string => table(2000, lined, rows.map((r) => r.map((c) => cell(para(c))).join("")));
    const file = (body: string): string => {
      const at = wordFile("Lettings.docx", body, undefined, "Lettings");
      withStyles(at, '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>');
      return at;
    };
    const english = [para("How the orchard is let", "Heading1"), para("The orchard is let by the season to one grower."), rents(["Plot", "Rent"], ["North", "£240 a year"])];
    const german = [para("Wie der Obstgarten verpachtet wird", "Heading1"), para("Der Obstgarten wird je Saison an einen Betrieb verpachtet."), rents(["Feld", "Pacht"], ["Nord", "240 £ im Jahr"])];
    const none = ["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="nil"/>`).join("");
    const beside = (of: readonly string[]): string => table(4680, none, of.map((e, k) => [e, german[k] ?? ""].map((c) => cell(`${c}${c.startsWith("<w:tbl>") ? para("") : ""}`)).join("")));
    expect(await findings(file(beside(english)), file(english.join("")))).toEqual([]);
    const plain = english.map((e) => e.replace('<w:pStyle w:val="Heading1"/>', ""));
    expect(await findings(file(beside(plain)), file(english.join("")))).toEqual([expect.stringContaining('a heading is plain text now: "How the orchard is let". Give it its heading style.')]);
  });

  it("says nothing of the look of a letter written out of a file of notes, which quotes a line of them", async () => {
    const file = (made: string, face: string, ...lines: string[]): string => {
      const at = wordFile("Orchard.docx", lines.map((l) => para(l, "Terms")).join(""), undefined, "Orchard");
      withStyles(at, `<w:style w:type="paragraph" w:styleId="Terms"><w:name w:val="Terms"/><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr></w:style>`);
      editStyles(at, (xml) => xml.replace("</cp:", `<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/">${made}</dcterms:created></cp:`), "/docProps/core.xml");
      return at;
    };
    const quoted = "Any grower may appeal to the committee within a month.";
    const notes = ["Plot 4, gate found open twice", "Grower rung on Monday", quoted, "Ladder still missing", "Hedge cut in part", "Rent paid to March", "Next visit in June", "Key number 12", "No dogs seen"];
    const letter = ["Dear neighbour", "Thank you for speaking to us about your lease.", "We will not end it this year.", quoted, "Yours sincerely", "The orchard committee"];
    expect(await findings(file("2026-12-22T17:30:00Z", "Calibri", ...letter), file("2025-03-02T09:14:00Z", "Georgia", ...notes))).toEqual([]);
  });

  /** The file with another day of making, as a library gives one that it writes from an empty document. */
  const anew = (bytes: Uint8Array): Uint8Array => editedPart(bytes, "docProps/core.xml", (xml) => xml.replace(/(<dcterms:created[^>]*>)[^<]*/u, "$12025-03-02T09:14:00Z"));

  it("names a workbook's typeface, and the fills, lines and bold words that none of the cells has any more that had them", async () => {
    // A new sheet may have what those cells lost.
    const totals = new XSheet("Totals");
    totals.line(1, 1, [{ v: "Paid in all", s: { font: { bold: true }, fill: "2F5D3A" } }]);
    const book = (dressed: boolean): Uint8Array => {
      const s = new XSheet("Rents");
      const font = dressed ? { name: "Georgia", size: 10 } : {};
      s.line(1, 1, ["Plot", "Rent", "Paid"].map((v) => ({ v, s: dressed ? { font: { ...font, bold: true }, fill: "2F5D3A" } : {} })));
      for (let r = 2; r < 9; r++) s.line(r, 1, [`Plot ${r}`, 200 + r, r].map((v) => ({ v, s: { font } })));
      return writeXlsx({ title: "Rents", sheets: dressed ? [s] : [s, totals], names: [], date1904: false });
    };
    const [old, again] = [written("Rents.xlsx", book(true)), written("Rents.xlsx", anew(book(false)))];
    expect((await findings(again, old)).filter((l) => l.startsWith("- the workbook"))).toEqual([
      `- the workbook: its look as a whole is another now: text in Calibri 11 (Georgia 10 before), no fill in the 3 cells that had one, nothing bold in the 3 cells that were. ${ASKED}`,
    ]);
    expect((await findings(written("Rents.xlsx", book(false)), old)).join()).not.toContain("as a whole");
  });

  it("names a deck's slides of another shape, and its typefaces", async () => {
    const plain = smallDeck("Lettings", [{ layout: "Title and Content", pieces: [titleOf("Lettings"), contentOf(["The orchard is let by the season", "The gate is locked at dusk"])] }]);
    const house = editedPart(plain, "ppt/theme/theme1.xml", (xml) => xml.replaceAll("Calibri Light", "Georgia").replaceAll("Calibri", "Verdana"));
    const narrow = editedPart(anew(plain), "ppt/presentation.xml", (xml) => xml.replace(/<p:sldSz [^>]*>/u, '<p:sldSz cx="9144000" cy="6858000"/>'));
    expect((await findings(written("Lettings.pptx", narrow), written("Lettings.pptx", house))).filter((l) => l.startsWith("- the deck"))).toEqual([
      `- the deck: its look as a whole is another now: 4:3 slides (16:9 before), titles in Calibri Light (Georgia before), text in Calibri (Verdana before). ${ASKED}`,
    ]);
  });
});
