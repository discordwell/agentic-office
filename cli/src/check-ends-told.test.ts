// ao check on a sentence that gives the least or the most of a table's rows, or how far two of them lie apart, once one
// row changed and the sentence did not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly string[])[];
const table = (rows: Rows): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="2000"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const HIRE: Rows = [["Craft", "A day", "Seats"], ["Skiff", "£12", "3"], ["Gig", "£18", "6"], ["Punt", "£15", "4"], ["Barge", "£40", "12"]];
/** What is said of the sentence over the table once its row `k` reads so. */
async function said(sentence: string, k: number, row: string): Promise<string[]> {
  const [now, was] = [HIRE.map((r, i) => (i === k ? row.split("|") : r)), HIRE].map((rows) => wordFile("Hire.docx", para(sentence) + table(rows)));
  const { text } = await runAo(["check", now ?? "", "--against", was ?? ""], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- the text")).map((l) => l.replace(/^- the text \(".*?"\): /u, "").replace(/ Make the two agree, .*$/u, ""));
}

it.each<[sentence: string, k: number, row: string, seen: string]>([
  ["Boats are for hire from £12 a day.", 1, "Skiff|£14|3", '"£12" was the least of the rows under "A day", and that is £14 now, for "Skiff".'],
  ["A day on the water costs up to £40.", 4, "Barge|£45|12", '"£40" was the most of the rows under "A day", and that is £45 now, for "Barge".'],
  ["Day hire: £12–£40.", 1, "Skiff|£14|3", '"£12" was the least of the rows under "A day", and that is £14 now, for "Skiff".'],
  ["A day costs between £12 and £40.", 4, "Barge|£45|12", '"£40" was the most of the rows under "A day", and that is £45 now, for "Barge".'],
  ["Our boats seat up to 12 people.", 4, "Barge|£40|14", '"12" was the most of the rows under "Seats", and that is 14 now, for "Barge".'],
  ["The largest boat seats 12.", 4, "Barge|£40|14", '"12" was the most of the rows under "Seats", and that is 14 now, for "Barge".'],
  ["A punt costs £3 less than a gig.", 3, "Punt|£16|4", '"£3" was the difference of "Punt" and "Gig", £15 and £18, which are £16 and £18 now: that is £2.'],
  ["The gig seats twice as many as the skiff.", 1, "Skiff|£12|4", '"twice" was said of "Gig" and "Skiff", 6 and 3, which are 6 and 4 now.'],
])("names %s", async (sentence, k, row, seen) => {
  expect(await said(sentence, k, row)).toEqual([seen]);
});

it.each<[sentence: string, k: number, row: string]>([
  ["Boats are for hire from £12 a day.", 2, "Gig|£20|6"],
  ["The budget runs up to £40.", 4, "Barge|£45|12"],
  ["Up to 12 helpers may come.", 4, "Barge|£40|14"],
  ["The dues went from £12 to £15.", 1, "Skiff|£14|3"],
  ["The cheapest boat seats 3.", 1, "Skiff|£12|4"],
  ["Each skiff costs £12.", 3, "Punt|£11|4"],
])("says nothing of %s", async (sentence, k, row) => {
  expect(await said(sentence, k, row)).toEqual([]);
});

it("names the new row that is less than what a sentence gives as the least, a boat or not", async () => {
  const sentence = "Boats are for hire from £12 a day.";
  const said = async (row: string): Promise<string[]> =>
    (await runAo(["check", wordFile("Hire.docx", para(sentence) + table([...HIRE, row.split("|")])), "--against", wordFile("Hire.docx", para(sentence) + table(HIRE))], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- the text"));
  for (const [row, name] of [["Life vest|£3|1", "Life vest"], ["Punt, old|£9|4", "Punt, old"]] as const) expect(await said(row)).toEqual([expect.stringContaining(`and that is ${row.split("|")[1] ?? ""} now, for "${name}".`)]);
});
