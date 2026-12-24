// ao check on a Word file with a table to fill in by hand, whose empty rows draw no words: its first row alone at a
// page's foot is named where the page has no room for the empty row under it, and not where that row stands there.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The stand-in draws a line each 20 pt from 72 pt down an A4 page: under the 35th there are 15 pt to the margin. */
const LOW = 35;
const row = (cells: readonly string[], height: number): string =>
  `<w:tr>${height === 0 ? "" : `<w:trPr><w:trHeight w:val="${height * 20}"/></w:trPr>`}${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const HEAD = ["Tide", "Boats"];
/** A table under `over` lines, its first row and three empty ones of this height, `then` under them. */
async function pageLines(over: number, height: number, then: readonly string[]): Promise<string[]> {
  const text = Array.from({ length: over }, (_, k) => `Berth ${k + 1} is swept at low water.`);
  const rows = [row(HEAD, 0), ...Array.from({ length: 3 }, () => row(["", ""], height))].join("");
  const table = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
  const file = wordFile("Berths.docx", text.map((l) => para(l)).join("") + table + (then.length === 0 ? "<w:p/>" : then.map((l) => para(l)).join("")));
  editStyles(file, (xml) => xml.replaceAll("Calibri", "Helvetica"));
  const { text: said } = await runAo(["check", file], drawing([[...text, HEAD.join("\t")], then]));
  return said.split("\n").filter((l) => l.startsWith("- page"));
}

const ALONE = /^- page 1, as LibreOffice ends the pages: the table "Tide Boats" starts at its foot with its first row alone, the other rows on page 2\. /u;

it("names the first row alone over empty ones the page has no room for, the table the file's last thing or not", async () => {
  const [said, ...more] = await pageLines(LOW - 1, 28, ["Hand the sheet to the warden."]);
  expect(said).toMatch(ALONE);
  // Else the mend leaves the heading over the table at the page's foot, and that is named next.
  expect(said).toMatch(/\(w:keepNext\) on the paragraphs of that row, and on the heading and the lines right over the table that lead to it, so that they go along\.$/u);
  expect(more).toEqual([]);
  expect(await pageLines(LOW - 1, 28, [])).toEqual([expect.stringMatching(ALONE)]);
});

it("says nothing where the empty row under it has room there", async () => {
  expect(await pageLines(LOW - 1, 0, ["Hand the sheet to the warden."])).toEqual([]);
  expect(await pageLines(LOW - 3, 28, ["Hand the sheet to the warden."])).toEqual([]);
});
