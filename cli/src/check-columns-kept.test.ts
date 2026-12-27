// ao check on typed tables whose columns hang on each other: one less another, feet beside metres, a change in percent, a
// balance that goes on from row to row, places by points, ages by years of birth. One figure changed alone is named with
// what the others make; a table that never kept such a thing, or keeps it, is not.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly string[])[];
const row = (cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const file = (rows: Rows): string =>
  wordFile("Quay.docx", `${para("The boats", "Heading1")}<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="2400"/>').join("")}</w:tblGrid>${rows.map(row).join("")}</w:tbl>${para("They lie at the long quay.")}`);
/** What is said once the cell in this row and column holds `text`. */
async function said(rows: Rows, ...changes: readonly (readonly [row: number, column: number, text: string])[]): Promise<string[]> {
  const now = rows.map((r, i) => r.map((c, k) => changes.find(([x, y]) => x === i && y === k)?.[2] ?? c));
  const { text } = await runAo(["check", file(now), "--against", file(rows)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const GIVEN = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.";

const SEATS: Rows = [["Boat", "Seats", "Booked", "Free"], ["Gig", "8", "5", "3"], ["Punt", "4", "4", "0"], ["Barge", "30", "18", "12"], ["Skiff", "2", "1", "1"]];
const FEET: Rows = [["Boat", "Length (m)", "Length (ft)"], ["Gig", "9.8", "32.2"], ["Punt", "5.2", "17.1"], ["Barge", "14.0", "45.9"], ["Skiff", "4.6", "15.1"]];
const RISES: Rows = [["Boat", "Was", "Is", "Change"], ["Gig", "£100", "£110", "+10%"], ["Punt", "£80", "£84", "+5%"], ["Barge", "£240", "£252", "+5%"], ["Skiff", "£60", "£66", "+10%"]];
it("names what a row's own columns make", async () => {
  expect(await said(SEATS, [3, 2, "21"])).toEqual([`- a table's row ("Barge | 30 | 21 | 12"): "Free" was "Seats" less "Booked" in all 4 rows that give them, and no longer is here: 30 less 21 makes 9, not 12. ${GIVEN}`]);
  expect(await said(SEATS, [3, 2, "21"], [3, 3, "9"])).toEqual([]);
  expect(await said(FEET, [1, 1, "8.9"])).toEqual([expect.stringContaining('"Length (ft)" was some 3.28 times "Length (m)" in all 4 rows that give them, and no longer is here: 3.28 times 8.9 makes 29.2, not 32.2.')]);
  expect(await said(FEET, [1, 1, "8.9"], [1, 2, "29.2"])).toEqual([]);
  expect(await said(RISES, [2, 2, "£88"])).toEqual([expect.stringContaining('"Change" was the change from "Was" to "Is" in all 4 rows that give them, and no longer is here: from £80 to £88 makes 10%, not 5%.')]);
});

const DUES: Rows = [["Week", "Paid in", "Paid out", "In the box"], ["1", "£40", "", "£40"], ["2", "£25", "£10", "£55"], ["3", "£60", "£5", "£110"], ["4", "£20", "", "£130"]];
it("names the row of a balance that does not go on from the one above it", async () => {
  expect(await said(DUES, [2, 1, "£35"])).toEqual([
    `- a table's row ("2 | £35 | £10 | £55"): each row of "In the box" went on from the one above it, and this one does not now: £40 and £35 less £10 makes £65, not £55. Reckon it and the rows under it anew, or, if these figures were given so, leave them and name this in your reply.`,
  ]);
  expect(await said(DUES, [2, 1, "£35"], [2, 3, "£65"])).toEqual([expect.stringContaining("£65 and £60 less £5 makes £120, not £110")]);
  expect(await said(DUES, [2, 1, "£35"], [2, 3, "£65"], [3, 3, "£120"], [4, 3, "£140"])).toEqual([]);
  const more = DUES.map((r, k) => r.map((c, j) => (k > 0 && j > 0 && c !== "" ? c.replace(/£(\d+)/u, (_, n: string) => `£${Number(n) * 100}`.replace(/(\d)(\d{3})$/u, "$1,$2")) : c)));
  expect(await said(more, [2, 1, "£3,500"])).toEqual([expect.stringContaining("£4,000 and £3,500 less £1,000 makes £6,500, not £5,500")]);
});

it("names places that no longer go by the points, and an age beside another year of birth", async () => {
  const points: Rows = [["Crew", "Points", "Place"], ["Gig", "42", "1"], ["Punt", "37", "2"], ["Barge", "31", "3"], ["Skiff", "28", "4"]];
  expect(await said(points, [3, 1, "39"])).toEqual([`- a table's row ("Barge | 39 | 3"): the places went by "Points", and 39 stands behind 37 now, at 3. Give the places anew, or, if these were given so, leave them and name this in your reply.`]);
  expect(await said(points, [3, 1, "35"])).toEqual([]);
  const crew: Rows = [["Name", "Born", "Age in 2031"], ["Ines", "1990", "41"], ["Tove", "1984", "47"], ["Per", "2001", "30"]];
  expect(await said(crew, [2, 1, "1986"])).toEqual([expect.stringContaining('"Born" and "Age in 2031" made 2031 in every row, and 1986 and 47 make 2033.')]);
  // A new one may have her birthday still to come in the year; one more year is wrong, and so is one less where the row stood there.
  const joined = async (age: string): Promise<string[]> => (await runAo(["check", file([...crew, ["Marta", "1995", age]]), "--against", file(crew)], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  expect(await joined("35")).toEqual([]);
  expect(await joined("37")).toEqual([expect.stringContaining("and 1995 and 37 make 2032.")]);
  expect(await said(crew, [2, 1, "1983"])).toEqual([expect.stringContaining("and 1983 and 47 make 2030.")]);
});

it("says nothing of numbers that never hung together", async () => {
  const stock: Rows = [["Boat", "Oars", "Ropes", "Cushions"], ["Gig", "8", "5", "4"], ["Punt", "4", "4", "2"], ["Barge", "30", "18", "12"], ["Skiff", "2", "3", "1"]];
  expect(await said(stock, [3, 2, "21"])).toEqual([]);
});
