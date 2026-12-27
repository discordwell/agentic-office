// ao check on a table's column that was three or more others together in every row, or the first of them less the rest,
// and on a due day that stood as long after another day in every row, once one cell of a row was changed alone.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly string[])[];
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /in all \d+ rows/u.test(l));
}
const table = (rows: Rows): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="1500"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const word = (rows: Rows): string => wordFile("Quay.docx", para("What the quay keeps of its boats.") + table(rows));
function book(rows: Rows): string {
  const s = new XSheet("Quay");
  s.cols.push({ min: 1, max: 7, width: 18 });
  s.line(1, 1, [{ v: "What the quay keeps of its boats" }]);
  rows.forEach((r, k) => s.line(k + 3, 1, r.map((v) => ({ v: /^\d+$/u.test(v) ? Number(v) : v }))));
  return bookFile("Quay.xlsx", [s]);
}
const of = (now: Rows, old: Rows): Promise<string[]> => said(word(now), word(old));
/** The rows with one of them written anew. */
const put = (rows: Rows, k: number, ...cells: string[]): Rows => [...rows.slice(0, k), cells, ...rows.slice(k + 1)];

const YEAR: Rows = [["Boat", "Q1", "Q2", "Q3", "Q4", "Year"], ["Skiff", "110", "240", "310", "90", "750"], ["Gig", "80", "214", "260", "71", "625"], ["Barge", "45", "–", "130", "20", "195"]];
const LEFT: Rows = [["Job", "Budget", "Spent", "Promised", "Reserve", "Left"], ["Slip", "£900", "£300", "£150", "£50", "£400"], ["Loft", "£1,200", "£700", "£100", "£120", "£280"], ["Mast", "£640", "£200", "£90", "£40", "£310"]];
const DUE: Rows = [["Bill", "Date", "Due", "Owed"], ["101", "3 March 2031", "2 April 2031", "£80"], ["102", "10 March 2031", "9 April 2031", "£95"], ["103", "14 March 2031", "13 April 2031", "£60"]];
const MONTHLY: Rows = [["Bill", "Date", "Payable"], ["101", "3 March 2031", "3 April 2031"], ["102", "10 April 2031", "10 May 2031"], ["103", "14 June 2031", "14 July 2031"]];

const ANEW = "Reckon it anew, or, if these figures were given so, leave them and name this in your reply.";
const SET = "Set it by the day it hangs on, or, if this one was given so, leave it and name this in your reply.";

it("names a row whose last figure no longer is the others together, in Word and in a workbook", async () => {
  const now = put(YEAR, 2, "Gig", "80", "214", "290", "71", "625");
  const seen = `"Year" was "Q1" to "Q4" together in all 3 rows, and no longer is here: 80, 214, 290 and 71 makes 655, not 625. ${ANEW}`;
  expect(await of(now, YEAR)).toEqual([`- a table's row ("Gig | 80 | 214 | 290 | 71 | 625"): ${seen}`]);
  expect(await said(book(now), book(YEAR))).toEqual([`- Quay!F5 ("Gig | 80 | 214 | 290 | 71 | 625"): ${seen}`]);
});

it("names a row whose rest no longer is the first figure less the others", async () => {
  expect(await of(put(LEFT, 1, "Slip", "£900", "£360", "£150", "£50", "£400"), LEFT)).toEqual([`- a table's row ("Slip | £900 | £360 | £150 | £50 | £400"): "Left" was "Budget" less "Spent", "Promised" and "Reserve" in all 3 rows, and no longer is here: £900 less £360, £150 and £50 makes 340, not £400. ${ANEW}`]);
});

it("names a due day that no longer stands as long after its day as in every row, by days and by months", async () => {
  expect(await of(put(DUE, 2, "102", "17 March 2031", "9 April 2031", "£95"), DUE)).toEqual([`- a table's row ("102 | 17 March 2031 | 9 April 2031 | £95"): "Due" was 30 days after "Date" in all 3 rows, and is 23 days after it here. ${SET}`]);
  expect(await of(put(MONTHLY, 2, "102", "10 April 2031", "17 May 2031"), MONTHLY)).toEqual([`- a table's row ("102 | 10 April 2031 | 17 May 2031"): "Payable" was 1 month after "Date" in all 3 rows, and is 37 days after it here. ${SET}`]);
});

it.each<[what: string, now: Rows, old: Rows]>([
  ["a row reckoned anew", put(YEAR, 2, "Gig", "80", "214", "290", "71", "655"), YEAR],
  ["a total that one row never kept", put(YEAR, 2, "Gig", "80", "214", "290", "71", "625"), put(YEAR, 1, "Skiff", "110", "240", "310", "90", "740")],
  ["figures rounded each for itself", put([["Boat", "Q1", "Q2", "Q3", "Year"], ["Skiff", "11.2", "24.1", "31.0", "66.3"], ["Gig", "8.4", "21.1", "26.3", "55.8"], ["Barge", "14.5", "33.0", "13.2", "60.7"]], 2, "Gig", "8.4", "21.1", "27.3", "56.9"), [["Boat", "Q1", "Q2", "Q3", "Year"], ["Skiff", "11.2", "24.1", "31.0", "66.3"], ["Gig", "8.4", "21.1", "26.3", "55.8"], ["Barge", "14.5", "33.0", "13.2", "60.7"]]],
  ["a bill whose two days moved together", put(DUE, 2, "102", "17 March 2031", "16 April 2031", "£95"), DUE],
  ["a bill whose two days were both set to others", put(DUE, 2, "102", "17 March 2031", "9 May 2031", "£95"), DUE],
  ["due days that hung on nothing", put(DUE, 2, "102", "17 March 2031", "9 April 2031", "£95"), put(DUE, 1, "101", "3 March 2031", "9 April 2031", "£80")],
])("says nothing of %s", async (_, now, old) => {
  expect(await of(now, old)).toEqual([]);
});
