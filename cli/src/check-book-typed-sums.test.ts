// ao check on numbers that a change typed beside the names of a list, each the sum of that name's rows on another sheet.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const LANDED: readonly (readonly [string, number])[] = [["Skiff", 1240], ["Gig", 865], ["Punt", 410], ["Skiff", 1135], ["Barge", 3380], ["Gig", 902], ["Punt", 388], ["Barge", 2975], ["Skiff", 1310]];
const BOATS = ["Skiff", "Gig", "Punt", "Barge"];
function loads(): XSheet {
  const s = new XSheet("Loads");
  s.line(1, 1, [{ v: "Boat" }, { v: "Landed (kg)" }]);
  LANDED.forEach(([boat, kg], k) => s.line(k + 2, 1, [{ v: boat }, { v: kg }]));
  return s;
}
/** Sheet "Year": the boats, with what `of` gives for each. */
function year(head: string, of: (boat: string, row: number) => XCell | null): XSheet {
  const s = new XSheet("Year");
  s.line(1, 1, [{ v: "Boat" }, { v: head }]);
  BOATS.forEach((boat, k) => { const cell = of(boat, k + 2); s.line(k + 2, 1, [{ v: boat }, ...(cell === null ? [] : [cell])]); });
  return s;
}
const kg = (boat: string): number => LANDED.filter(([b]) => b === boat).reduce((sum, [, n]) => sum + n, 0);
const trips = (boat: string): number => LANDED.filter(([b]) => b === boat).length;
async function lines(now: XSheet, old: XSheet = year("Landed", () => null)): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Boats.xlsx", [loads(), now]), "--against", bookFile("Boats, as they were.xlsx", [loads(), old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("numbers are typed"));
}
const STAY = "they stay as they are when one of those is corrected. Have formulas";
const THEN = "in B2 and so on down, then run ao check on it with --values, which works them out and stores them.";

it("names the sums typed into a column that was empty, with the formula for the first", async () => {
  expect(await lines(year("Landed", (b) => ({ v: kg(b) })))).toEqual([
    `- sheet "Year", B2 to B5: the 4 numbers are typed, each the sum of its rows under "Landed (kg)" on sheet "Loads": ${STAY} add them, \`=SUMIF(Loads!$A$2:$A$10,A2,Loads!$B$2:$B$10)\` ${THEN}`,
  ]);
  expect(await lines(year("Landed (t)", (b) => ({ v: Math.round(kg(b) / 10) / 100 })))).toEqual([
    `- sheet "Year", B2 to B5: the 4 numbers are typed, each the sum of its rows under "Landed (kg)" on sheet "Loads", divided by 1000: ${STAY} add them, \`=ROUND(SUMIF(Loads!$A$2:$A$10,A2,Loads!$B$2:$B$10)/1000,2)\` ${THEN}`,
  ]);
});

it("says nothing of sums that were set once, by their heading or by the live ones beside them", async () => {
  for (const head of ["As closed on 31 March", "Budget 2033"]) expect(await lines(year(head, (b) => ({ v: kg(b) })))).toEqual([]);
  const beside = (of: (row: number) => string): XSheet => {
    const s = year("Landed", (b) => ({ v: kg(b) }));
    s.put(1, 3, { v: "Now" });
    BOATS.forEach((b, k) => s.put(k + 2, 3, { f: of(k + 2), v: kg(b) }));
    return s;
  };
  expect(await lines(beside((r) => `SUMIF(Loads!$A$2:$A$10,A${r},Loads!$B$2:$B$10)`))).toEqual([]);
  expect(await lines(beside((r) => `B${r}/SUM(Loads!$B$2:$B$10)`))).toHaveLength(1);
});

it("says nothing of formulas, of numbers that are not all the sums, of too few of them, and of a workbook that had such a column", async () => {
  expect(await lines(year("Landed", (b, r) => ({ f: `SUMIF(Loads!A2:A10,A${r},Loads!B2:B10)`, v: kg(b) })))).toEqual([]);
  expect(await lines(year("Landed", (b) => ({ v: kg(b) + (b === "Punt" ? 5 : 0) })))).toEqual([]);
  // Three trips, two, two and two: so few different numbers may be counts of anything.
  expect(await lines(year("Trips", (b) => ({ v: trips(b) })))).toEqual([]);
  expect(await lines(year("Landed", (b) => ({ v: kg(b) })), year("Landed", (b) => ({ v: kg(b) })))).toEqual([]);
});
