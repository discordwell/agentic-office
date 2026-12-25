// ao check on the rows a table gained: one that shows in the look of the document's other table, and not of the rows
// beside it, is named, with the look it lacks. A row that looks as its neighbours do is not, nor one in a table whose rows
// differ among themselves.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

type Row = readonly [words: readonly string[], size: number, face?: string];
/** A list of tides: a sentence, a table with its heading row and `rows`, each in a size and typeface of its own, and one of fares in two typefaces. */
const tides = (rows: readonly Row[]): string => {
  const cell = (words: string, size: number, face: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${size * 2}"/></w:rPr><w:t>${words}</w:t></w:r></w:p></w:tc>`;
  const table = (all: readonly Row[]): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2400"/>'.repeat(3)}</w:tblGrid>${all
      .map(([words, size, face = "Calibri"]) => `<w:tr>${words.map((w) => cell(w, size, face)).join("")}</w:tr>`)
      .join("")}</w:tbl>`;
  const fares = table([[["Who", "One way", "Return"], 11], [["Grown", "4", "7"], 11], [["Child", "2", "3"], 9, "Arial"]]);
  return wordFile("Tides.docx", para("The ferry leaves an hour before high water, and waits for nobody.") + table([[["Day", "Boat", "High water"], 10], ...rows]) + para("Pay on board.") + fares);
};
const STOOD: readonly Row[] = [[["Mon", "Heron", "07:12"], 9], [["Tue", "Plover", "07:58"], 9], [["Wed", "Heron", "08:41"], 9]];
const thursday = (size: number, face = "Calibri"): Row => [["Thu", "Heron", "09:20"], size, face];

it("names a new row that shows in another size, or in another typeface, than the rows beside it", async () => {
  expect(await findings(tides([...STOOD, thursday(11)]), tides(STOOD))).toEqual([
    '- the text: a new table row shows in Calibri 11, where the rows beside it show in Calibri 9: "Thu | Heron | 09:20". Give its cells the look of the row above, run by run, as a copy of that row has it.',
  ]);
  expect(await findings(tides([...STOOD, thursday(9, "Arial"), [["Fri", "Plover", "10:03"], 9, "Arial"]]), tides(STOOD))).toEqual([
    expect.stringContaining('2 new table rows show in Arial 9, where the rows beside them show in Calibri 9: "Thu | Heron | 09:20", "Fri | Plover | 10:03". Give their cells the look of the row above'),
  ]);
});

it("names a new row in a look that no cell of the document had once only", async () => {
  expect(await findings(tides([...STOOD, thursday(16)]), tides(STOOD))).toEqual([expect.stringContaining("3 new paragraphs show in Calibri 16, where the document's other table cells show in")]);
});

it("says nothing of a new row that looks as the others do, of one among rows that differ, or of one beside a single row", async () => {
  expect(await findings(tides([...STOOD, thursday(9)]), tides(STOOD))).toEqual([]);
  const mixed: readonly Row[] = [[["Mon", "Heron", "07:12"], 9], [["Tue", "Plover", "07:58"], 10]];
  expect(await findings(tides([...mixed, thursday(11)]), tides(mixed))).toEqual([]);
  expect(await findings(tides([...STOOD.slice(0, 1), thursday(11)]), tides(STOOD.slice(0, 1)))).toEqual([]);
});
