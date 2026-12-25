// ao check on a colour rule whose formula speaks of the row above the first one of its range.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** 30 rows under a heading, with one colour rule. */
function items(sqref: string, formula: string): string {
  const s = shortColumn(30, 30);
  s.conditional.splice(0, s.conditional.length, { sqref, formula, dxf: "good" });
  return bookFile("Stock.xlsx", [s]);
}
const check = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.includes("colour rule"));

it("names a rule written for the row above its range", async () => {
  expect(await check(items("A2:C31", "$C1>100"))).toEqual([
    '- sheet "Items", the colour rule of A2:C31: its formula, `$C1>100`, is read for row 2, the first of its range, so each row is coloured by the one above it. Write `$C2>100`, or say in your reply that the row above is meant.',
  ]);
});

it("says nothing of a rule for its own row, of one that compares a row with the one above, of a fixed cell, or of one that stood", async () => {
  expect(await check(items("A2:C31", "$C2>100"))).toEqual([]);
  expect(await check(items("A2:C31", "$C2<>$C1"))).toEqual([]);
  expect(await check(items("A2:C31", "$C$1>100"))).toEqual([]);
  expect(await check(items("A2:C31", "$C1>100"), items("A2:C31", "$C1>100"))).toEqual([]);
});
