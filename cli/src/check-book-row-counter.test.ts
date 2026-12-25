// ao check on the column of numbers from 0 that pandas writes beside a table for its rows.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Typed = NonNullable<XCell["v"]>;
/** Sheet "Hives": a heading row whose first cell may be bare, and the rows under it. */
function hives(heads: readonly (string | null)[], rows: readonly (readonly Typed[])[]): string {
  const s = new XSheet("Hives");
  s.cols.push({ min: 1, max: 1, width: 14 });
  s.line(1, 1, heads.map((v) => (v === null ? {} : { v })));
  rows.forEach((row, k) => s.line(k + 2, 1, row.map((v) => ({ v }))));
  return bookFile("Hives.xlsx", [s]);
}
const check = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

const NAMED = ["Orchard", "Lane", "Mill", "Porch"].map((name, k) => [k, name, 11 + k] as const);
const COUNTS = 'sheet "Hives", A2 to A5: they count the rows from 0 under no heading, as pandas writes its index beside a table. Write the table without them (pandas: `index=False`), or give the column a heading that says what they are.';

it("names the rows' count of a table under a bare heading, or under the one that pandas gives a bare one", async () => {
  expect(await check(hives([null, "Hive", "Frames"], NAMED))).toEqual([`- ${COUNTS}`]);
  expect(await check(hives(["Unnamed: 0", "Hive", "Frames"], NAMED))).toEqual([
    '- sheet "Hives", A1: a cell shows a program\'s word for no value: "Unnamed: 0". Write the value there, or leave the cell empty.',
    `- ${COUNTS}`,
  ]);
});

it("says nothing of a count with a heading, of one that starts at 1, of a grid of figures, nor of what stood there", async () => {
  expect(await check(hives(["Row", "Hive", "Frames"], NAMED))).toEqual([]);
  expect(await check(hives([null, "Hive", "Frames"], NAMED.map(([k, ...rest]) => [k + 1, ...rest])))).toEqual([]);
  expect(await check(hives([null, "Monday", "Tuesday"], [0, 1, 2, 3].map((h) => [h, h * 3, h * 5])))).toEqual([]);
  const had = hives([null, "Hive", "Frames"], NAMED);
  expect(await check(hives([null, "Hive", "Frames"], [...NAMED, [4, "Gate", 9]]), had)).toEqual([]);
});
