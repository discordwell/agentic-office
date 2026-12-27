// ao check on a monthly report brought on by a month: its table has the new figures, and a sentence beside it keeps one
// of last month's, calls the wrong row the most, or says "up" of what went down.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TOOK = { May: [412, 388, 97], June: [455, 371, 120], July: [430, 402, 95] } as const;
type Month = keyof typeof TOOK;
const CRAFT = ["Skiffs", "Gigs", "Punts"];
const change = (from: number, to: number): string => `${to < from ? "-" : "+"}£${Math.abs(to - from)}`;
const sum = (month: Month): number => TOOK[month].reduce((n, v) => n + v, 0);

/** The report of a month: a heading, its sentences and the table of that month beside the one before. */
function report(before: Month, month: Month, lines: readonly string[]): string {
  const rows = [
    ["Craft", before, month, "Change"],
    ...CRAFT.map((c, k) => [c, `£${TOOK[before][k]}`, `£${TOOK[month][k]}`, change(TOOK[before][k] ?? 0, TOOK[month][k] ?? 0)]),
    ["Total", `£${sum(before)}`, `£${sum(month)}`, change(sum(before), sum(month))],
  ];
  const table = `<w:tbl><w:tblPr/><w:tblGrid>${"<w:gridCol/>".repeat(4)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
  return wordFile("Hire report.docx", `${para(`Hire in ${month}`, "Heading1")}${lines.map((l) => para(l)).join("")}${table}`);
}
async function said(line: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", report("June", "July", [line]), "--against", report("May", "June", [was])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HIRES = "Hires came to £946, up £49 on May.";
const MOST = "Skiffs brought in the most, £455, and Punts the least, £120.";
const GIGS = "Gigs fell by £17 to £371.";

it.each([
  ["Hires came to £927, down £49 on June.", HIRES, '"£49" was the figure of "Total" in a table, under "Change", which says "-£19" now'],
  [HIRES, HIRES, '"£946" is what "Total" had under "June", and under "July", which the title over it names, it has "£927"'],
  ["Gigs rose by £31 to £371.", GIGS, '"£371" is what "Gigs" had under "June", and under "July", which the title over it names, it has "£402"'],
])("names a figure of last month in a sentence of this one: %s", async (line, was, seen) => {
  expect(await said(line, was)).toEqual([expect.stringContaining(seen)]);
});

it.each([
  ["Gigs brought in the most, £402, and Punts the least, £95.", 'it calls "Gigs" the largest, which is £402 in the table now, and "Skiffs" is £430. Write what the table shows.'],
  ["Skiffs brought in the most, £430, and Gigs the least, £402.", 'it calls "Gigs" the smallest, which is £402 in the table now, and "Punts" is £95. Write what the table shows.'],
])("names a row called the most or the least that another one is: %s", async (line, seen) => {
  expect(await said(line, MOST)).toEqual([expect.stringContaining(seen)]);
});

it.each([
  ["Hires came to £927, up £19 on June.", HIRES, 'it says "up", and a table gives "-£19" for "Total" under "Change"'],
  ["Gigs fell by £31 to £402.", GIGS, 'it says "fell", and a table gives "+£31" for "Gigs" under "Change"'],
  ["Gigs fell from £371 to £402.", "Gigs fell from £388 to £371.", "£402 is more than £371"],
  ["Hires rose to £927 from £946 the month before.", "Hires rose to £946 from £897 the month before.", "£927 is less than £946"],
  ["Hires were £927, up from £946.", "Hires were £946, up from £897.", "£927 is less than £946"],
  ["Hires grew for the third month, to £927.", "Hires grew for the second month, to £946.", 'it says "grew", and "Total" went from £946 under "June" to £927 under "July" in a table'],
])("names a verb that goes the other way than its figures: %s", async (line, was, seen) => {
  expect(await said(line, was)).toEqual([expect.stringContaining(`${seen}. Put right the word or the figure, whichever is wrong.`)]);
});

it.each([
  ["Hires came to £927, down £19 on June.", HIRES],
  ["Skiffs brought in the most, £430, and Punts the least, £95.", MOST],
  ["Gigs rose by £31 to £402. In June they fell by £17 to £371.", GIGS],
  ["Gigs came to £402, and £17 of it is still owed.", GIGS],
  ["Skiffs brought in the most, £430; the most they ever made was £455 in June.", MOST],
  ["Hires came to £927 in July, after £946 in June.", HIRES],
  ["Gigs were up £31 at £402, skiffs down £25.", GIGS],
  ["Punts, the largest craft, brought in £95.", "Punts, the largest craft, brought in £120."],
  ["The loft cut its price from £9 a day to £12 a half day in the end.", "The loft let the oars go."],
])("names nothing where the words are right or speak of something else: %s", async (line, was) => {
  expect(await said(line, was)).toEqual([]);
});
