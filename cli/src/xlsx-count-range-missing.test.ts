// A formula that counts, sums or averages the rows that pass its tests, COUNTIFS, SUMIFS and their like, takes a range
// of cells before each test. One where such a range is left out, or holds words or a number, is not written, and the
// receipt names the argument that should be the range; a range worked out by INDEX or OFFSET, or a name, is one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The save of `formulas` in F2, F3 and on, in a book of four craft, their piers in B and their beams in C. */
async function saved(formulas: readonly string[]): Promise<{ exit: number; text: string; sheet: string }> {
  const s = new XSheet("Moorings");
  s.line(1, 1, [{ v: "Craft" }, { v: "Pier" }, { v: "Beam" }]);
  const craft: [string, string, number][] = [
    ["Teal", "east", 7],
    ["Plover", "west", 9],
    ["Dunlin", "east", 12],
    ["Knot", "west", 6],
  ];
  craft.forEach(([name, pier, long], k) => s.line(k + 2, 1, [{ v: name }, { v: pier }, { v: long }]));
  const file = bookFile("Moorings.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Moorings.md");
  const lines = formulas.map((f, k) => `F${k + 2}: ${f}\n`).join("");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines}`);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, text: r.text, sheet: readFileSync(path, "utf8") };
}

it.each([
  ['=COUNTIFS(B2:B5,"east",">7",C2:C5)', 'gives COUNTIFS ">7" as its argument 3', "COUNTIFS(range, test, range, test)"],
  ['=COUNTIFS(B2:B5,"east",">"&C2,C2:C5,"<20")', 'gives COUNTIFS ">"&C2 as its argument 3', "COUNTIFS(range, test, range, test)"],
  ['=COUNTIFS(B2:B5,"east",,">7")', "gives COUNTIFS nothing as its argument 3", "COUNTIFS(range, test, range, test)"],
  ['=COUNTIF("east",B2:B5)', 'gives COUNTIF "east" as its argument 1', "COUNTIF(range, test)"],
  ['=SUMIFS(B2:B5,"east",C2:C5)', 'gives SUMIFS "east" as its argument 2', "SUMIFS(cells to sum, range, test, range, test)"],
  ['=ROUND(SUMIF(B2:B5,"east",4),1)', "gives SUMIF 4 as its argument 3", "SUMIF(range, test, cells to sum)"],
  ['=AVERAGEIFS(C2:C5,LEFT(B2:B5,1),"e")', "gives AVERAGEIFS LEFT(B2:B5,1) as its argument 2", "AVERAGEIFS(cells to average, range, test, range, test)"],
])("%s is refused by the argument that is no range", async (formula, gives, form) => {
  const r = await saved([formula]);
  expect(r.exit).toBe(1);
  expect(r.text).toContain(`not written, since ${formula} ${gives}, where a range of cells goes: write it as ${form}`);
  expect(r.sheet).toContain(`F2: ${formula}\n`);
});

it("a range that INDEX, OFFSET or brackets give is taken", async () => {
  const r = await saved([
    '=COUNTIFS(INDEX(A2:C5,0,2),"east")',
    '=COUNTIFS(OFFSET(B2,0,0,4,1),"east",C2:C5,">"&C2)',
    '=COUNTIF((B2:B5),"west")',
    '=SUMIF(B2:B5,"west",C2)',
    '=SUMIFS(C2:INDEX(C2:C5,4),B2:B5,"east")',
  ]);
  expect(r.exit, r.text).toBe(0);
  expect([...r.sheet.matchAll(/→ (\d+)/gu)].map((m) => m[1])).toEqual(["2", "1", "2", "15", "19"]);
});

it("a range where the test goes is refused as before", async () => {
  const r = await saved(["=COUNTIFS(B2:B5,B2:B5)"]);
  expect(r.exit).toBe(1);
  expect(r.text).toContain("reads a range where one value is taken");
});
