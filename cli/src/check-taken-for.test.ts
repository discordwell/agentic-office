// ao check on formulas that take a value for another kind: a number or a day held against a text, a day in a condition
// that each computer reads in its own order, words with a space too many, and empty cells that MONTH takes for January.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const DAY = { numFmt: "d mmm yyyy" } as const;
const PAID = ["Yes", "No", "yes ", "Yes", "Yes "];
/** Sheet "Hires": five hires with their day, 3 January 2031 the first, the fee and whether it is paid; the formulas `more` stand from F2 down. */
function hires(more: readonly XCell[], paid: readonly string[] = PAID): string {
  const s = new XSheet("Hires");
  s.cols.push({ min: 1, max: 6, width: 14 });
  s.line(1, 1, ["Day", "Boat", "Fee", "Paid"].map((v) => ({ v })));
  s.put(1, 6, { v: "In all" });
  paid.forEach((v, k) => s.line(k + 2, 1, [{ v: 47851 + k * 12, s: DAY }, { v: ["Skiff", "Gig", "Punt"][k % 3] ?? "" }, { v: 210 + k * 60 }, { v }]));
  more.forEach((c, k) => s.put(k + 2, 6, c));
  return bookFile("Hires.xlsx", [s]);
}
async function said(file: string): Promise<string[]> {
  const { text } = await runAo(["check", file], { PATH: "" });
  return text.split("\n").filter((l) => /against the text|order of days|passed over|January/u.test(l));
}

it("names a number and a day held against a text", async () => {
  const always = "and to Excel every text is more than any number: the answer is FALSE whatever stands there";
  expect(await said(hires([{ f: 'IF(C2>"300","dear","fair")', v: "fair" }]))).toEqual([`- sheet "Hires", F2: \`>\` holds C2, a number, against the text "300", ${always}. Write 300 without the quotation marks.`]);
  expect(await said(hires([{ f: 'IF(A2>="15 January 2031","late","in time")', v: "in time" }]))).toEqual([`- sheet "Hires", F2: \`>=\` holds A2, a day, against the text "15 January 2031", ${always}. Write the day as DATE(year,month,day).`]);
  expect(await said(hires([{ f: 'IF(LEFT(C2,1)="2","two","other")', v: "two" }, { f: 'IF(D2="Yes",1,0)', v: 1 }]))).toEqual([]);
});

it("names a day in a condition that is read by the order each computer is set to", async () => {
  expect(await said(hires([{ f: 'COUNTIF(A2:A6,">=01/02/2031")', v: 2 }]))).toEqual([
    '- sheet "Hires", F2: the condition ">=01/02/2031" is read in the order of days and months that each computer is set to: another day on one set to the other order. Write the day as DATE, ">="&DATE(year,month,day).',
  ]);
  expect(await said(hires([{ f: 'COUNTIF(A2:A6,">=2031-02-01")', v: 2 }, { f: 'COUNTIF(A2:A6,">="&DATE(2031,2,1))', v: 2 }]))).toEqual([]);
});

it("names cells that hold the words asked for with a space too many", async () => {
  expect(await said(hires([{ f: 'SUMIFS(C2:C6,B2:B6,"Skiff",D2:D6,"Yes")', v: 210 }]))).toEqual([
    '- sheet "Hires", F2: rows of "Yes" in D2:D6 are passed over, D4 and D6, where the same words stand with a space more or less: "yes ". Put the words right in those cells, or, where the list is to stay as it is, say in your reply that they are not counted.',
  ]);
  expect(await said(hires([{ f: 'COUNTIF(D2:D6,"Yes")', v: 4 }], ["Yes", "no", "yes", "YES", "Yes"]))).toEqual([]);
});

it("names empty rows that are counted with January, and none where something else leaves them out", async () => {
  expect(await said(hires([{ f: "SUMPRODUCT(--(MONTH(A2:A30)=1))", v: 27 }]))).toEqual([
    '- sheet "Hires", F2: MONTH takes an empty cell for January, and 24 cells of A2:A30 are empty: each is counted. Ask for a filled cell too, *(A2:A30<>"").',
  ]);
  const right = ["(MONTH(A2:A30)=1)*C2:C30", "(MONTH(A2:A30)=1)*(YEAR(A2:A30)=2031)", "--(MONTH(A2:A6)=1)", "--(MONTH(A2:A30)=2)"];
  expect(await said(hires(right.map((f) => ({ f: `SUMPRODUCT(${f})`, v: 1 }))))).toEqual([]);
});
