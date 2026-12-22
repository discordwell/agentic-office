// ao check on a Word file whose column break ends a paragraph, so that the next column begins with that paragraph's empty
// end; and nothing where the break stands before the column's first words, or where the text is in one column.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editMain, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TURN = '<w:r><w:br w:type="column"/></w:r>';
const singers = (turn: string, tenors: string, columns = 2): string => {
  const file = wordFile("Programme.docx", [para("Sopranos"), para("Ada Birch"), turn, tenors, para("Sam Ode")].join(""));
  editMain(file, (xml) => xml.replace("</w:sectPr>", `<w:cols w:num="${columns}" w:space="720"/></w:sectPr>`));
  return file;
};

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the column that begins under an empty line, with the old file and without it", async () => {
  const said =
    '- the column that begins with "Tenors": an empty line stands above it, so it begins lower than the column before, since the column break ends the paragraph before it. Put the column break into the paragraph of those words, before its first word.';
  expect(await findings(singers(`<w:p>${TURN}</w:p>`, para("Tenors")))).toEqual([said]);
  const behind = singers(`<w:p><w:r><w:t>Pia Haukeli</w:t></w:r>${TURN}</w:p>`, para("Tenors"));
  expect(await findings(behind, singers("", para("Tenors")))).toEqual([said]);
  expect(await findings(behind, copied(behind, "was.docx"))).toEqual([]);
});

it("says nothing of a break before the column's first words, of text in one column, or of an empty line put there", async () => {
  expect(await findings(singers("", `<w:p>${TURN}<w:r><w:t>Tenors</w:t></w:r></w:p>`))).toEqual([]);
  expect(await findings(singers(`<w:p>${TURN}</w:p>`, para("Tenors"), 1))).toEqual([]);
  expect(await findings(singers(`<w:p>${TURN}</w:p>`, para("")))).toEqual([]);
});
