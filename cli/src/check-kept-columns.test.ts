// ao check on what a table's column held in every row before the change and no longer does: shares that came to 100%, a
// number that no two rows had, rows in the order of their days or counted one by one, and an end after its start, and on
// two columns that say the same since names went out of one.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly string[])[];
const LINE = /came to 100%|stands (?:twice|\d+ times)|was counted|were counted|in the order of their days|" is after "|in every cell|the same twice/u;
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => LINE.test(l));
}
const table = (rows: Rows): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="2000"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const word = (rows: Rows): string => wordFile("Quay.docx", para("What the quay keeps of its boats.") + table(rows));
function book(rows: Rows): string {
  const s = new XSheet("Quay");
  s.cols.push({ min: 1, max: 4, width: 18 });
  s.line(1, 1, [{ v: "What the quay keeps of its boats" }]);
  rows.forEach((r, k) => s.line(k + 3, 1, r.map((v) => ({ v }))));
  return bookFile("Quay.xlsx", [s]);
}
/** What is said of the rows changed, in a Word file. */
const of = (now: Rows, old: Rows): Promise<string[]> => said(word(now), word(old));

const SHARES: Rows = [["Boat", "Share"], ["Skiff", "40%"], ["Gig", "35%"], ["Barge", "25%"]];
const BY_BOAT: Rows = [["Boat", "Share"], ["Skiff", "30%"], ["Gig", "25%"], ["Barge", "20%"], ["Punt", "15%"], ["Dory", "10%"]];
const DAYS: Rows = [["Day", "Boat"], ["2 March 2027", "Skiff"], ["6 April 2027", "Gig"], ["4 May 2027", "Barge"], ["1 June 2027", "Punt"]];
const JOBS: Rows = [["No", "Boat"], ["Q-101", "Skiff"], ["Q-102", "Gig"], ["Q-103", "Barge"]];
const COUNTED: Rows = [["", "Boat"], ["1.", "Skiff"], ["2.", "Gig"], ["3.", "Barge"]];
const LET: Rows = [["From", "To", "Boat"], ["2 March 2027", "9 March 2027", "Skiff"], ["6 April 2027", "13 April 2027", "Gig"], ["4 May 2027", "11 May 2027", "Barge"]];
/** The rows with one of them written anew. */
const put = (rows: Rows, k: number, ...cells: string[]): Rows => [...rows.slice(0, k), cells, ...rows.slice(k + 1)];

it("names shares that came to 100% and no longer do", async () => {
  const fix = "Make them add up to the whole again, or, if these figures were given so, leave them and name this in your reply.";
  expect(await of(put(SHARES, 1, "Skiff", "45%"), SHARES)).toEqual([`- a table's row ("Skiff | 45%"): the shares under "Share" came to 100% and come to 105% now. ${fix}`]);
  expect(await said(book(put(SHARES, 1, "Skiff", "45%")), book(SHARES))).toEqual([`- Quay!B4 ("Skiff | 45%"): the shares under "Share" came to 100% and come to 105% now. ${fix}`]);
  expect(await of(put(SHARES, 4, "Punt", "10%"), SHARES)).toHaveLength(1);
  expect(await of([["Boat", "Share"], ["Skiff", "45%"], ["Gig", "35%"]], SHARES)).toHaveLength(1);
  expect(await of(BY_BOAT.slice(0, 5), BY_BOAT)).toEqual([`- a table's row ("Skiff | 30%"): the shares under "Share" came to 100% and come to 90% now. ${fix}`]);
});

it.each<[what: string, now: Rows, old: Rows]>([
  ["shares that come to 100% again", [["Boat", "Share"], ["Skiff", "45%"], ["Gig", "30%"], ["Barge", "25%"]], SHARES],
  ["shares worked out anew and rounded", [["Boat", "Share"], ["Skiff", "33%"], ["Gig", "33%"], ["Barge", "33%"]], SHARES],
  ["a part of the price that each pays down", [["Boat", "Down"], ["Skiff", "30%"], ["Gig", "25%"], ["Barge", "25%"], ["Punt", "25%"]], [["Boat", "Down"], ["Skiff", "25%"], ["Gig", "25%"], ["Barge", "25%"], ["Punt", "25%"]]],
  ["the largest shares, kept alone as they were", BY_BOAT.slice(0, 4), BY_BOAT],
])("says nothing of %s", async (_, now, old) => {
  expect(await of(now, old)).toEqual([]);
});

it("names a number that two rows have since a row was put in, and whole rows twice once", async () => {
  const fix = "Give one of the rows a number of its own, or, if both are meant to have this one, name it in your reply.";
  expect(await of(put(JOBS, 4, "Q-103", "Punt"), JOBS)).toEqual([`- a table's row ("Q-103 | Punt"): "Q-103" stands twice under "No", where each row had a number of its own. ${fix}`]);
  expect(await said(book(put(JOBS, 4, "Q-103", "Punt")), book(JOBS))).toEqual([`- Quay!A7 ("Q-103 | Punt"): "Q-103" stands twice under "No", where each row had a number of its own. ${fix}`]);
  expect(await of(put(JOBS, 4, "Q-104", "Punt"), JOBS)).toEqual([]);
  // Berths are no numbers of their rows: two boats may lie at one.
  const berths = JOBS.map(([no = "", boat = ""], k) => [boat, k === 0 ? "Berth" : no]);
  expect(await of(put(berths, 4, "Punt", "Q-103"), berths)).toEqual([]);
});

it("does not name a number that two rows share, as a bill that two pay or one with a credit note", async () => {
  const bills: Rows = [["No", "For", "Cost"], ["Q-101", "Rope", "£80"], ["Q-102", "Glazes", "£240"], ["Q-103", "Hives", "£55"]];
  const paid = (...rows: Rows): Rows => [...bills.slice(0, 2), ...rows, ...bills.slice(3)];
  expect(await of(paid(["Q-102", "Glazes, the kiln", "£150"], ["Q-102", "Glazes, the loft", "£90"]), bills)).toEqual([]);
  expect(await of(paid(["Q-102", "Glazes", "£240"], ["Q-102", "Credit for two pots", "−£40"]), bills)).toEqual([]);
  expect(await of(paid(["Q-102", "Glazes", "£240"], ["Q-102", "Brushes", "£40"]), bills)).toEqual([expect.stringContaining('"Q-102" stands twice under "No"')]);
});

it("names a row that leaves a number out where the rows were counted one by one", async () => {
  expect(await of(put(COUNTED, 4, "5.", "Punt"), COUNTED)).toEqual([
    `- a table's row ("5. | Punt"): the rows in this column were counted one by one, and "5." stands after "3." now. Number the rows one by one again, or, if this number is meant, name it in your reply.`,
  ]);
  expect(await of(put(COUNTED, 4, "4.", "Punt"), COUNTED)).toEqual([]);
  // Whoever takes a row out may keep the numbers that others name.
  expect(await of([...COUNTED.slice(0, 2), ...COUNTED.slice(3)], COUNTED)).toEqual([]);
});

it("names a row that stands out of the order of the days, and none where the rows had none", async () => {
  expect(await of(put(DAYS, 5, "20 April 2027", "Canoe"), DAYS)).toEqual([
    `- a table's row ("20 April 2027 | Canoe"): the rows stood in the order of their days under "Day", and "20 April 2027" stands after "1 June 2027" now. Put the row at its place by its day, or, if it is meant to stand there, name it in your reply.`,
  ]);
  expect(await of(put(DAYS, 1, "8 April 2027", "Skiff"), DAYS)).toEqual([expect.stringContaining(`and "8 April 2027" stands before "6 April 2027" now`)]);
  expect(await of(put(DAYS, 5, "20 June 2027", "Canoe"), DAYS)).toEqual([]);
  // By its number the new row stands where it should.
  const counted = (rows: Rows): Rows => rows.map((r, k) => [k === 0 ? "No" : `${k}`, ...r]);
  expect(await of(counted(put(DAYS, 5, "20 April 2027", "Canoe")), counted(DAYS))).toEqual([]);
  expect(await of(counted(put(DAYS, 2, "6 May 2027", "Gig")), counted(DAYS))).toEqual([expect.stringContaining(`"6 May 2027" stands before "4 May 2027" now`)]);
  const loose = put(DAYS, 4, "1 February 2027", "Punt");
  expect(await of(put(loose, 5, "20 April 2027", "Canoe"), loose)).toEqual([]);
});

it("names an end that stands before its start, and not a day paid before it was due", async () => {
  expect(await of(put(LET, 2, "16 April 2027", "13 April 2027", "Gig"), LET)).toEqual([
    `- a table's row ("16 April 2027 | 13 April 2027 | Gig"): "16 April 2027" under "From" is after "13 April 2027" under "To". Put right the one that is wrong, or, if both were given so, leave them and name this in your reply.`,
  ]);
  expect(await of(put(LET, 2, "10 April 2027", "13 April 2027", "Gig"), LET)).toEqual([]);
  const paid = put(LET, 0, "Paid", "Due", "Boat");
  expect(await of(put(paid, 2, "16 April 2027", "13 April 2027", "Gig"), paid)).toEqual([]);
});

it("names two columns that say the same in several rows since names were taken out of one, and not where one row does or they did before", async () => {
  const crew: Rows = [["Name", "Post", "Boat"], ["Ann Teal", "Boatman", "Skiff"], ["Karl Wren", "Keeper of the slip", "Gig"], ["Tove Berg", "Sailmaker", "Barge"]];
  const posts = crew.map((r, k) => (k === 0 ? ["Post held", ...r.slice(1)] : [r[1] ?? "", ...r.slice(1)]));
  const fix = "Write in the first column what tells the rows apart, or, if nothing may, one column is enough; if both are meant so, name it in your reply.";
  expect(await of(posts, crew)).toEqual([`- a table's row ("Boatman | Boatman | Skiff"): "Boatman" stands under "Post held" and again under "Post", and 2 more rows say the same twice, as none did before. ${fix}`]);
  expect(await said(book(posts), book(crew))).toHaveLength(1);
  expect(await of(put(crew, 1, "Boatman", "Boatman", "Skiff"), crew)).toEqual([]);
  // Who may do what: a yes under two heads tells nothing of either.
  const may = (...hoist: readonly string[]): Rows => [["Who", "May sail", "May hoist"], ["Ann Teal", "Yes", hoist[0] ?? ""], ["Karl Wren", "Yes", hoist[1] ?? ""], ["Tove Berg", "No", hoist[2] ?? ""], ["Per Strand", "Yes", hoist[3] ?? ""]];
  expect(await of(may("Yes", "Yes", "Yes", "Yes"), may("No", "No", "Yes", "No"))).toEqual([]);
  expect(await of(put(posts, 1, "Boatman", "Boatman", "Punt"), posts)).toEqual([]);
  expect(await of(crew.map((r, k) => (k === 0 ? r : ["[withheld]", "[withheld]", ...r.slice(2)])), crew)).toEqual([]);
});
