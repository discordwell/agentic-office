// ao check on Word files that parse and that Word does not open, a cell with no paragraph last, text, rows, alignments and
// marks out of their place, or opens without some of their words; and nothing of what Word opens whole.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (held: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${held}</w:tc>`;
const table = (rows: string): string => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const run = (words: string): string => `<w:r><w:t>${words}</w:t></w:r>`;
const [quince, damson] = [para("Quince"), para("Damson")];

async function findings(body: string): Promise<string[]> {
  const { text } = await runAo(["check", wordFile("Orchard.docx", body + para("The trees stand in rows."))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a cell that no paragraph ends, for which Word does not open the file", async () => {
  const said = (at: string, seen: string): string[] => [
    `- ${at}: Word does not open this file as it is: ${seen}. Put a paragraph last in the cell, an empty one if it is to say nothing (python-docx: cell.add_paragraph()).`,
  ];
  expect(await findings(table(row(quince, table(row(damson, quince)))))).toEqual(said('the table that begins "Quince Damson Quince", row 1, cell 2', "that cell ends in a table, with no paragraph after it"));
  expect(await findings(table(row(quince, "") + row(quince, damson)))).toEqual(said('the table that begins "Quince Quince Damson", row 1, cell 2', "that cell holds no paragraph"));
});

const STOPS = "Word does not open this file as it is";
const UNSEEN = "Word opens the file and shows none of these words";
it.each([
  ["a paragraph in a paragraph", `<w:p>${run("Outer")}${para("Inner")}</w:p>`, '"Inner"', `${UNSEEN}: a paragraph stands inside another`, "Take it out of the other, to a place after it"],
  ["a run in a run", `<w:p><w:r><w:t>Outer</w:t>${run("Inner")}</w:r></w:p>`, '"Inner"', `${UNSEEN}: a run of text stands inside another`, "Take it out of the other, to a place after it"],
  ["a table in a paragraph", `<w:p>${table(row(quince, damson))}</w:p>`, '"Quince Damson"', `${STOPS}: a table stands inside a paragraph`, "Take it out of the paragraph, to a place after it"],
  ["text in no run", "<w:p><w:t>Bare</w:t></w:p>", '"Bare"', `${STOPS}: text stands in a paragraph with no run around it`, "Put it in a run: <w:r><w:t>"],
  ["a run in no paragraph", run("Bare"), '"Bare"', `${STOPS}: a run of text stands outside a paragraph`, "Put it in a paragraph: <w:p><w:r>"],
  ["a row of no cells", table(`${row(quince, damson)}<w:tr/>`), '"Quince Damson"', `${STOPS}: a table's row has no cell`, "Give the row its cells, or take it out"],
  ["an alignment that is none", `<w:p><w:pPr><w:jc w:val="middle"/></w:pPr>${run("Medlar")}</w:p>`, '"Medlar"', `${STOPS}: <w:jc w:val="middle"/> is no alignment`, "Write left, center, right or both (justified)"],
  ["a run straight in a cell", table(`<w:tr><w:tc>${run("Bare")}${quince}</w:tc>${cell(damson)}</w:tr>`), '"Bare"', `${STOPS}: a run of text stands in a table's cell outside a paragraph`, "Put it in a paragraph: <w:p><w:r>"],
  ["text straight in a link", '<w:p><w:hyperlink w:anchor="_top"><w:t>Bare</w:t></w:hyperlink></w:p>', '"Bare"', `${STOPS}: text stands in a link with no run around it`, "Put it in a run: <w:r><w:t>"],
  ["a cell's place that is none", table(`<w:tr><w:tc><w:tcPr><w:vAlign w:val="middle"/></w:tcPr>${quince}</w:tc>${cell(damson)}</w:tr>`), '"Quince"', `${STOPS}: <w:vAlign w:val="middle"/> is no place between top and bottom`, "Write top, center or bottom"],
  ["a highlight in hex", `<w:p><w:r><w:rPr><w:highlight w:val="ffee00"/></w:rPr><w:t>Medlar</w:t></w:r></w:p>`, '"Medlar"', `${STOPS}: <w:highlight w:val="ffee00"/> is no colour of a highlight`, 'Write one of its names, as yellow, green, cyan or lightGray, or shade the run in any colour: <w:shd w:val="clear" w:color="auto" w:fill="FFEE00"/>'],
  ["a length with a comma", `<w:p><w:pPr><w:ind w:left="2,54cm"/></w:pPr>${run("Medlar")}</w:p>`, '"Medlar"', `${STOPS}: w:left="2,54cm" on <w:ind> is no length`, "Write it as a whole number of twentieths of a point: 1440"],
  ["deleted text that stands as text", `<w:p><w:del w:id="5" w:author="Mira" w:date="2026-01-05T09:00:00Z">${run("Medlar")}</w:del></w:p>`, '"Medlar"', `${STOPS}: text that a tracked deletion takes out stands in <w:t>`, "Write it in <w:delText>"],
  ["a link of no address", `<w:p><w:hyperlink r:id="rId77" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${run("Medlar")}</w:hyperlink></w:p>`, '"Medlar"', `${STOPS}: the link has an r:id ("rId77") that /word/_rels/document.xml.rels does not hold`, "Give it the address there, or take it off the words"],
  ["a comment's mark alone", `<w:p>${run("Medlar")}<w:r><w:commentReference w:id="7"/></w:r></w:p>`, '"Medlar"', `${STOPS}: the mark of a comment stands there, and the file holds no such comment`, "Write the comment, or take its mark out"],
])("names %s", async (_, body, at, seen, fix) => {
  expect(await findings(body)).toEqual([`- ${at}: ${seen}. ${fix}.`]);
});

it("says nothing of a cell that ends in a content control, of text in links and tracked changes, nor of what Word opens whole", async () => {
  const control = `<w:sdt><w:sdtPr/><w:sdtContent>${damson}</w:sdtContent></w:sdt>`;
  const tracked = `<w:p><w:ins w:id="5" w:author="Mira" w:date="2026-01-05T09:00:00Z">${run("Medlar")}</w:ins><w:hyperlink w:anchor="_top">${run("top")}</w:hyperlink></w:p>`;
  const whole = `<w:p><w:pPr><w:ind w:left="36pt" w:right="1.5cm"/><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:highlight w:val="none"/><w:sz w:val="21.5"/><w:u w:val="true"/></w:rPr><w:t>Sloe</w:t></w:r></w:p>`;
  expect(await findings(table(row(quince, control)) + tracked + whole + table(""))).toEqual([]);
});

it("names a page's header that the file does not hold, or gives no type of one", async () => {
  const file = wordFile("Orchard.docx", quince, para("Autumn list"));
  const edited = async (part: string, from: RegExp, to: string): Promise<string[]> => {
    const opened = openPackage(readFileSync(file), DEFAULT_LIMITS);
    const read = opened.ok ? partXml(opened.doc, part as PartName) : undefined;
    if (!opened.ok || read?.ok !== true) throw new Error("the file does not read");
    const r = replaceParts(opened.doc, [{ part: part as PartName, text: read.xml.text.replace(from, to) }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const { text } = await runAo(["check", written("Orchard.docx", savePackage(r.doc))], { PATH: "" });
    return text.split("\n").filter((l) => l.includes(STOPS));
  };
  expect(await edited("/word/_rels/document.xml.rels", /header1\.xml/u, "header9.xml")).toEqual([expect.stringMatching(/^- the page's header: .*\/word\/header9\.xml/u)]);
  expect(await edited("/[Content_Types].xml", /<Override PartName="\/word\/header1\.xml"[^>]*>/u, "")).toEqual([expect.stringMatching(/^- the page's header: .*Override PartName="\/word\/header1\.xml"/u)]);
});
