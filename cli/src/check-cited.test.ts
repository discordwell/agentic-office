// ao check on a sentence that names a table's row and gives the figure the row had before the change.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("was the figure of"));
}
const KEEP = "Make the two agree, or, if these words are meant to stay, name it in your reply.";
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="2000"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
/** What the boats at a quay paid, a sentence over the table; the Gig's dues and loads and the Punt's dues as given. */
const report = (line: string, dues: string, loads: string, punt = "£870"): string =>
  wordFile("Dues.docx", `${para("What the quay took in from its boats this year.")}${para(line)}${table([["Boat", "Dues", "Loads"], ["Skiff", "£1,240", "31"], ["Gig", dues, loads], ["Barge", "£2,310", "44"], ["Punt", punt, "12"]])}`);

it.each<[line: string, words: string]>([
  ["The Gig paid £980 this year.", `"£980" was the figure of "Gig" in a table, under "Dues", which says "£1,120" now`],
  ["The Gig took 28 loads to the quay.", `"28" was the figure of "Gig" in a table, under "Loads", which says "35" now`],
])("names the figure a sentence still gives: %s", async (line, words) => {
  expect(await said(report(line, "£1,120", "35"), report(line, "£980", "28"))).toEqual([`- the text ("${line}"): ${words}. ${KEEP}`]);
});

it.each([
  "£980 went on tar for the slipway.",
  "The Gig, once £980 a year, is let.",
  "The Gig's dues rose from £980 in the spring.",
  "The Gig carried 28 people on the day of the fair.",
  "The Gig's loads are put down at level 28, by the door.",
  "On 28 May the Gig was let.",
  "The Gig paid £1,120 this year, and £980 went on tar.",
  "The Gig paid £980 when it was let.",
  "The treasurer wrote “the Gig paid £980 to the quay” in May's book.",
])("says nothing of a figure of something else, or of before: %s", async (line) => {
  expect(await said(report(line, "£1,120", "35"), report(line, "£980", "28"))).toEqual([]);
});

it("says nothing of a figure that another row of the column has", async () => {
  const line = "The Gig and the Punt, which paid £980, are let.";
  expect(await said(report(line, "£1,120", "35", "£980"), report(line, "£980", "28", "£980"))).toEqual([]);
});

it("names it in a workbook's note under the list, and nothing where the note went along", async () => {
  const book = (note: string, dues: number): string => {
    const s = new XSheet("Dues");
    for (const [k, row] of [["Boat", "Dues"], ["Skiff", 1240], ["Gig", dues], ["Barge", 2310]].entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
    s.line(7, 1, [{ v: note }]);
    return bookFile("Dues.xlsx", [s]);
  };
  const note = "The Gig paid £980 this year.";
  expect(await said(book(note, 1120), book(note, 980))).toEqual([`- Dues!A7 ("${note}"): "£980" was the figure of "Gig" in a table, under "Dues", which says "1120" now. ${KEEP}`]);
  expect(await said(book("The Gig paid £1,120 this year.", 1120), book(note, 980))).toEqual([]);
});

it("says nothing of words on a year that the table over them was taken on from, and names the figure where it is that year's still", async () => {
  const book = (year: number, dues: number): string => {
    const s = new XSheet("Dues");
    for (const [k, row] of [[`Dues in ${year}`], ["Boat", "Dues"], ["Skiff", 1240], ["Gig", dues], ["Barge", 2310]].entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
    ["The Gig paid £980 in 2030, its best year so far.", "The Barge came to the quay in 2030."].forEach((v, k) => s.line(k + 8, 1, [{ v }]));
    return bookFile("Dues.xlsx", [s]);
  };
  expect(await said(book(2031, 875), book(2030, 980))).toEqual([]);
  expect(await said(book(2030, 875), book(2030, 980))).toEqual([expect.stringContaining('"£980" was the figure of "Gig" in a table, which says "875" now')]);
});
