// An XLOOKUP or XMATCH that gives one value is written as any other formula, with the prefix Excel's files have and the
// value Excel shows, one that searches a list it works out as an array formula; one that gives several cells is refused
// with the form of INDEX to write in its place, which is written.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** A wood, its girth and its plot in a row each, beech twice; D2 holds a wood, D3 nothing, D4 a 0. */
const WOODS = [
  ...["A1: wood", "B1: girth", "C1: plot"],
  ...["A2: beech", "B2: 31", "C2: north", "D2: spruce"],
  ...["A3: spruce", "B3: 18", "C3: east"],
  ...["A4: beech", "B4: 44", "C4: south", "D4: 0"],
  ...["A5: maple", "B5: 27", "C5: west"],
];

/** The first sheet's part as the file holds it. */
function sheetXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const part = opened.ok ? partXml(opened.doc, "/xl/worksheets/sheet1.xml" as PartName) : undefined;
  if (part?.ok !== true) throw new Error("the workbook does not open");
  return part.xml.text;
}

describe("a lookup of one value", () => {
  it.each([
    ["the last of two alike", 'XLOOKUP("beech",A1:A5,B1:B5,,0,-1)', 44],
    ["the first of two alike", 'XLOOKUP("beech",A2:A5,B2:B5)', 31],
    ["a cell's value, joined to a text", 'XLOOKUP(D2,A2:A5,C2:C5)&"!"', "east!"],
    ["one the list has not", 'XLOOKUP("hazel",A2:A5,B2:B5,"none")', "none"],
    ["one it has not, with nothing given for that", 'XLOOKUP("hazel",A2:A5,B2:B5)', "#N/A"],
    ["by a wildcard", 'XLOOKUP("m*",A2:A5,B2:B5,,2)', 27],
    ["the next smaller", "XLOOKUP(40,B2:B5,A2:A5,,-1)", "beech"],
    ["along a row", 'XLOOKUP("girth",A1:C1,A3:C3)', 18],
    ["in whole columns", "XLOOKUP(D2,A:A,B:B)", 18],
    ["in a list in braces", 'XLOOKUP(2,{1,2,3},{"low","mid","high"})', "mid"],
    ["inside other functions", 'IF(SUM(XLOOKUP("maple",A2:A5,B2:B5),1)>20,ROUND(XLOOKUP(D2,A2:A5,B2:B5)/4,1),0)', 4.5],
    ["by XMATCH", 'XMATCH("beech",A2:A5,0,-1)*INDEX(B2:B5,XMATCH("maple",A2:A5))', 81],
    ["an empty cell in a full list", 'XLOOKUP(D3,A2:A5,B2:B5,"none")', "none"],
  ])("is written with its value: %s", async (_, formula, value) => {
    const { values, receipt } = await typedFormulas(WOODS, [formula, "E1"]);
    expect(values, receipt).toEqual([value, value]);
  });

  it("finds no empty cell for a 0, and holds no value for an empty cell looked for among empty cells", async () => {
    const zeros = [...WOODS, "B7: 0", "A7: hazel"];
    const { values, receipt } = await typedFormulas(zeros, ["XLOOKUP(D4,B2:B9,A2:A9)", "XLOOKUP(D3,B2:B9,A2:A9)"]);
    expect(values, receipt).toEqual(["hazel", null]);
    expect(receipt).toContain('=IF(E2="","",XLOOKUP(E2,A2:A9,B2:B9))');
  });

  it("stands in the file as a plain formula with its prefix, however it was typed, and over a table the same save makes", async () => {
    const file = join(dirname(written("seed.txt", new Uint8Array())), "Woods.xlsx");
    await runAo(["new", file], NO_RENDERER);
    const typed = ["F2: =XLOOKUP(44,Woods[girth],Woods[plot])", "F3: =_xlfn.xlookup(44,B2:B5,C2:C5)", "F4: =_xlfn.IFNA(F2,0)"];
    const lines = ["# Sheet1", ...WOODS, ...typed];
    writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
    appendFileSync(join(`${file}.ao`, "format.md"), "A1:C5: table Woods\n");
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    const xml = sheetXml(file);
    const cells = ["F2", "F3", "F4"].map((at) => new RegExp(`<c r="${at}"[^>]*>(.*?)</c>`, "u").exec(xml)?.[1]);
    expect(cells).toEqual([
      "<f>_xlfn.XLOOKUP(44,Woods[girth],Woods[plot])</f><v>south</v>",
      "<f>_xlfn.XLOOKUP(44,B2:B5,C2:C5)</f><v>south</v>",
      "<f>_xlfn.IFNA(F2,0)</f><v>south</v>",
    ]);
  });
});

describe("a lookup of several values, or in a list it works out", () => {
  it.each([
    ["several columns", 'XLOOKUP("maple",A2:A5,B2:C5)', "XLOOKUP give several cells"],
    ["several columns to another lookup", 'XLOOKUP("plot",B1:C1,XLOOKUP("maple",A2:A5,B2:C5))', "XLOOKUP give several cells"],
    ["a range from one to another", 'SUM(XLOOKUP("beech",A2:A5,B2:B5):XLOOKUP("maple",A2:A5,B2:B5))', "XLOOKUP give several cells"],
    ["several values looked for", "XLOOKUP(D2:D3,A2:A5,B2:B5)", "several values at once"],
    ["ranges of two lengths", 'XLOOKUP("maple",A2:A5,B2:B9)', "not as long as the one it searches"],
    ["a list of two columns", 'XMATCH("maple",A2:B5)', "more than one column"],
  ])("is refused, and named with what to write: %s", async (_, formula, why) => {
    const { values, receipt } = await typedFormulas(WOODS, [formula], 1);
    expect(values).toEqual([null]);
    const line = receipt.split("\n").find((l) => l.includes("not written, since")) ?? receipt;
    expect(line).toContain(why);
    expect(line).toMatch(/XLOOKUP/u);
    expect(line).toMatch(/=(?:INDEX|XLOOKUP)\(/u);
  });

  it("is written with its value where the list it works out is as long as the one it gives from", async () => {
    const { values, receipt } = await typedFormulas(WOODS, ['XLOOKUP(1,(A2:A5="beech")*(B2:B5>40),C2:C5)']);
    expect(values, receipt).toEqual(["south"]);
  });

  it("the forms of INDEX named there are written with their values", async () => {
    const forms = [
      'INDEX(B2:C5,MATCH("maple",A2:A5,0),2)',
      'INDEX(B2:C5,MATCH("maple",A2:A5,0),MATCH("plot",B1:C1,0))',
      'INDEX(C2:C5,MATCH(1,INDEX((A2:A5="beech")*(B2:B5>40),0),0))',
      'SUM(INDEX(B2:B5,MATCH("beech",A2:A5,0)):INDEX(B2:B5,MATCH("maple",A2:A5,0)))',
    ];
    const { values, receipt } = await typedFormulas(WOODS, forms);
    expect(values, receipt).toEqual(["west", "west", "south", 120]);
  });
});
