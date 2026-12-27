// ao check on rows of a Word table that count more columns than the table has, or fewer, as a script leaves them that
// copies a cell which spans two columns into a place of one, or takes a cell out.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Cell = readonly [words: string, span?: number, merge?: string];
const cell = ([words, span = 1, merge = ""]: Cell): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${span === 1 ? "" : `<w:gridSpan w:val="${span}"/>`}${merge}</w:tcPr>${para(words)}</w:tc>`;
const HEADS: readonly Cell[] = [["Hour"], ["Slipway"], ["Oar loft"]];
const rooms = (day: string, ...rows: readonly (readonly Cell[])[]): string =>
  `${para(day)}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${[HEADS, ...rows].map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
const week = (...tables: readonly string[]): string => wordFile("Rooms.docx", `${tables.join("")}${para("Ask at the quay for a key.")}`);
const NINE: readonly Cell[] = [["9:00"], ["Skiffs"], ["Oars"]];
const TEN: readonly Cell[] = [["10:00"], ["Gigs"], ["Sails"]];
const [START, ON] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];

async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names rows that count a column too many since a cell that spans two was copied into them", async () => {
  const was = week(rooms("Monday", NINE, TEN), rooms("Tuesday", NINE, TEN));
  const now = week(rooms("Monday", NINE, TEN), rooms("Tuesday", [["9:00"], ["Barges", 2, START], ["Oars"]], [["10:00"], ["", 2, ON], ["Sails"]]));
  expect(await said(now, was)).toContain(
    '- the table "Hour | Slipway | Oar loft" under "Tuesday": 2 of its rows, from "9:00 | Barges | Oars" on, count 4 columns where the table has 3: a cell in each spans several columns and is as wide as one, so the cells after it belong to other columns than they stand under. Take the w:gridSpan off that cell in each (the 2nd in the first of them).',
  );
});

it("names a row that lost a cell", async () => {
  expect(await said(week(rooms("Monday", NINE, [["10:00"], ["Sails"]])), week(rooms("Monday", NINE, [["10:00"], [""], ["Sails"]])))).toContain(
    '- the table "Hour | Slipway | Oar loft": its row "10:00 | Sails" counts 2 columns where the table has 3, so the cells after it belong to other columns than they stand under. Give the row cells for 3 columns, each counted as often as its w:gridSpan says.',
  );
});

it("says nothing of a cell that spans two columns for real, of empty columns beside a row, or of a table that was so", async () => {
  const lines = async (now: string, was: string): Promise<string[]> => (await said(now, was)).filter((l) => l.includes("where the table has"));
  const plain = week(rooms("Monday", NINE, TEN));
  expect(await lines(week(rooms("Monday", NINE, [["10:00"], ["Gigs and sails", 2]])), plain)).toEqual([]);
  const beside = rooms("Monday", NINE, [["10:00"], ["Gigs"]]).replace(/<w:tr>(?=(?:(?!<w:tr>).)*10:00)/su, '<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>');
  expect(await lines(week(beside), plain)).toEqual([]);
  const odd = (word: string): string => week(rooms("Monday", NINE, [["10:00"], [word, 2], ["Sails"]]));
  expect(await lines(odd("Barges"), odd("Gigs"))).toEqual([]);
  // Word lays a table by its rows, whatever the list of its widths says.
  const pasted = rooms("Monday", NINE, TEN).replace('<w:gridCol w:w="2000"/>'.repeat(3), '<w:gridCol w:w="4000"/><w:gridCol w:w="2000"/>');
  expect(await lines(week(pasted), week(rooms("Tuesday", NINE)))).toEqual([]);
});
