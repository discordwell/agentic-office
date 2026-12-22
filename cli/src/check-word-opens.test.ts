// ao check on Word files that parse and that Word does not open, or may call damaged: a cell with no paragraph last, and
// text, rows, marks and measures against the format; and nothing where a program may write them so.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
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
const damaged = (at: string, seen: string, fix: string): string[] => [`- ${at}: ${seen}: Word may call the file damaged or leave it out. ${fix}.`];

it("names a cell that no paragraph ends, for which Word does not open the file", async () => {
  const said = (at: string, seen: string): string[] => [
    `- ${at}: Word does not open this file, though other programs do: ${seen}. Put a paragraph last in the cell, an empty one if it is to say nothing (python-docx: cell.add_paragraph()).`,
  ];
  expect(await findings(table(row(quince, table(row(damson, quince)))))).toEqual(said('the table that begins "Quince Damson Quince", row 1, cell 2', "that cell ends in a table, with no paragraph after it"));
  expect(await findings(table(row(quince, "") + row(quince, damson)))).toEqual(said('the table that begins "Quince Quince Damson", row 1, cell 2', "that cell holds no paragraph"));
});

it.each([
  ["a paragraph in a paragraph", `<w:p>${run("Outer")}${para("Inner")}</w:p>`, '"Inner"', "a paragraph stands inside a paragraph", "Take it out of there, to a place of its own"],
  ["text in no run", "<w:p><w:t>Bare</w:t></w:p>", '"Bare"', "text with no run around it (<w:t>) stands inside a paragraph", "Put it in a run: <w:r><w:t>"],
  ["a row of no cells", table(`${row(quince, damson)}<w:tr/>`), '"Quince Damson"', "a table's row has no cell", "Give the row its cells, or take it out"],
  ["a size with a fraction", `<w:p><w:r><w:rPr><w:sz w:val="21.5"/></w:rPr><w:t>Medlar</w:t></w:r></w:p>`, '"Medlar"', '<w:sz w:val="21.5"> has a fraction where only a whole number may stand', "Round it, and each other such number the script writes"],
  ["a comment's mark alone", `<w:p>${run("Medlar")}<w:r><w:commentReference w:id="7"/></w:r></w:p>`, '"Medlar"', "the mark of a comment stands there, and the file holds no such comment", "Write the comment, or take its mark out"],
])("names %s", async (_, body, at, seen, fix) => {
  expect(await findings(body)).toEqual(damaged(at, seen, fix));
});

it("says nothing of a cell that ends in a content control, or of text in links and tracked changes", async () => {
  const control = `<w:sdt><w:sdtPr/><w:sdtContent>${damson}</w:sdtContent></w:sdt>`;
  const tracked = `<w:p><w:ins w:id="5" w:author="Mira" w:date="2026-01-05T09:00:00Z">${run("Medlar")}</w:ins><w:hyperlink w:anchor="_top">${run("top")}</w:hyperlink></w:p>`;
  expect(await findings(table(row(quince, control)) + tracked)).toEqual([]);
});
