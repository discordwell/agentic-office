// ao check on a list that formulas add up by the words of a column: a word written there that none of them asks for, and
// a word of the summary written anew that stands in no row of the list.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOATS = ["Skiff", "Punt", "Dinghy", "Punt", "Skiff", "Dinghy", "Punt"];
interface Made {
  readonly boats?: readonly string[];
  readonly asked?: readonly string[];
  /** The formula of a boat's sum, its word in A of the row. */
  readonly sum?: (row: number) => string;
  readonly list?: string;
}
/** Sheet "Hires": a hire a row from row 2, its boat in A and its hours in B; sheet "Sums": a boat a row, its hours in B. */
function book({ boats = BOATS, asked = ["Skiff", "Punt", "Dinghy"], sum = (row) => `SUMIF(Hires!A$2:A$8,A${row},Hires!B$2:B$8)`, list }: Made = {}): string {
  const [hires, sums] = [new XSheet("Hires"), new XSheet("Sums")];
  for (const s of [hires, sums]) s.cols.push({ min: 1, max: 2, width: 18 });
  hires.line(1, 1, [{ v: "Boat" }, { v: "Hours" }]);
  boats.forEach((v, k) => hires.line(k + 2, 1, [{ v }, { v: k + 1 }]));
  if (list !== undefined) hires.validations.push({ sqref: "A2:A8", type: "list", formula1: list });
  sums.line(1, 1, [{ v: "Boat" }, { v: "Hours" }]);
  asked.forEach((v, k) => sums.line(k + 2, 1, [{ v }, { f: sum(k + 2), v: 1 } satisfies XCell]));
  return bookFile("Hires.xlsx", [hires, sums]);
}
const said = async (now: Made, old: Made = {}): Promise<string[]> =>
  (await runAo(["check", book(now), "--against", book(old)], { PATH: "" })).text.split("\n").filter((l) => /^- .*(?:none of their figures|counted by none)/u.test(l));
const withOne = (word: string, at = 3): string[] => BOATS.map((b, k) => (k === at ? word : b));

it("names a word of the list that no formula of the summary asks for", async () => {
  expect(await said({ boats: withOne("Punts") })).toEqual([
    '- sheet "Hires", A5: it holds "Punts", which no formula that picks the column\'s rows by their word asks for: sheet "Sums", B2 to B4 ask for "Skiff", "Punt" and "Dinghy", so this row is in none of their figures. Write "Punt" there, or give the word a row of its own beside those formulas.',
  ]);
  expect(await said({ boats: withOne("Punt ") })).toHaveLength(1);
  expect((await said({ boats: withOne("Canoe") }))[0]).toContain("Give the word a row of its own beside those formulas, or write it as one of them asks for it.");
  // Capitals are the same word to Excel, and a new boat has its row.
  expect(await said({ boats: withOne("punt") })).toEqual([]);
  expect(await said({ boats: withOne("Canoe"), asked: ["Skiff", "Punt", "Dinghy", "Canoe"] })).toEqual([]);
});

it("names a word of the summary that stands in no row of the list any more", async () => {
  expect(await said({ asked: ["Skiff", "Punts", "Dinghy"] })).toEqual([
    '- sheet "Sums", A3: it holds "Punts" now, which stands in no row of Hires!A2:A8, where sheet "Sums", B3 looks for it: "Punt" still stands there and is counted by none. Write the word as the list has it, or change it in the list\'s rows too.',
  ]);
  // Both sides were given the new name.
  expect(await said({ asked: ["Skiff", "Barge", "Dinghy"], boats: BOATS.map((b) => (b === "Punt" ? "Barge" : b)) })).toEqual([]);
});

it("says nothing of a summary that left words out before, asks by a rule, or whose list refuses the word", async () => {
  const some = { asked: ["Skiff", "Punt"] };
  expect(await said({ ...some, boats: withOne("Canoe") }, some)).toEqual([]);
  const other = { sum: (row: number): string => (row === 4 ? 'SUMIF(Hires!A$2:A$8,"<>"&A2,Hires!B$2:B$8)' : `SUMIF(Hires!A$2:A$8,A${row},Hires!B$2:B$8)`) };
  expect(await said({ ...other, boats: withOne("Canoe") }, other)).toEqual([]);
  const list = '"Skiff,Punt,Dinghy"';
  expect(await said({ list, boats: withOne("Canoe") }, { list })).toEqual([]);
});

it("says nothing of a word that the summary leaves out on purpose", async () => {
  /** The hires counted by two boats typed in the formulas, or summed by the boats beside them, and what stands under those. */
  const summed = (boats: readonly string[], sums: readonly string[], ...under: readonly string[]): string => {
    const [hires, s] = [new XSheet("Hires"), new XSheet("Sums")];
    hires.line(1, 1, [{ v: "Boat" }, { v: "Hours" }]);
    boats.forEach((v, k) => hires.line(k + 2, 1, [{ v }, { v: k + 1 }]));
    ["Skiff", "Punt"].forEach((v, k) => s.line(k + 1, 1, [{ v }, { f: sums[k] ?? "", v: 3 }]));
    under.forEach((f, k) => s.line(k + 3, 1, [{ v: "Others" }, { f, v: 3 }]));
    return bookFile("Hires.xlsx", [hires, s]);
  };
  const [old, now] = [BOATS.map((b) => (b === "Dinghy" ? "Punt" : b)), withOne("Canoe").map((b) => (b === "Dinghy" ? "Punt" : b))];
  const lines = async (...how: readonly [readonly string[], ...string[]]): Promise<string[]> =>
    (await runAo(["check", summed(now, ...how), "--against", summed(old, ...how)], { PATH: "" })).text.split("\n").filter((l) => l.includes("none of their figures"));
  const [typed, beside] = [['COUNTIF(Hires!A$2:A$8,"Skiff")', 'COUNTIF(Hires!A$2:A$8,"Punt")'], ["SUMIF(Hires!A$2:A$8,A1,Hires!B$2:B$8)", "SUMIF(Hires!A$2:A$8,A2,Hires!B$2:B$8)"]];
  expect(await lines(typed)).toEqual([]);
  expect(await lines(typed, "SUM(B1:B2)")).toHaveLength(1);
  expect(await lines(beside, "SUM(Hires!B$2:B$8)-SUM(B1:B2)")).toEqual([]);
  expect(await lines(beside, "SUM(B1:B2)")).toHaveLength(1);
});

it("takes the rows between two lists that the summary reads for no part of either", async () => {
  const between = [...BOATS, "Weather", "Rain", "Sun"];
  const both = { sum: (row: number): string => `SUMIF(Hires!A$2:A$8,A${row},Hires!B$2:B$8)+SUMIF(Hires!A$12:A$13,A${row},Hires!B$12:B$13)` };
  expect(await said({ ...both, boats: [...between, "Skiff", "Punt"] }, { boats: between })).toEqual([]);
  expect(await said({ ...both, boats: [...between, "Skiff", "Punts"] }, { boats: between })).toEqual([expect.stringContaining('sheet "Hires", A13: it holds "Punts"')]);
});
