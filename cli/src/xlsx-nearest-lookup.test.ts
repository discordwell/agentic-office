// A lookup of the nearest value, typed new: over whole columns, a range longer than its table, a table with empty rows
// or a heading in it, and from a cell left empty, it stores what Excel shows. Excel passes over an empty cell and over
// a cell of another kind, takes the last of equal values and reads an empty cell it looks for as 0; and in a list out
// of order what it gives depends on where its search lands, so such a cell stores no value and the receipt names it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Grams and fee in A and B, a text list in C; G and H the same steps with empty rows and a note below; row 20 across. */
const TABLE = [
  "A1: grams",
  "B1: fee",
  "C1: kind",
  "A2: 0",
  "B2: 1.1",
  "C2: card",
  "A3: 100",
  "B3: 1.9",
  "C3: letter",
  "A4: 500",
  "B4: 3.4",
  "C4: parcel",
  "A5: 2000",
  "B5: 6.8",
  "C5: tube",
  "G1: grams",
  "H1: fee",
  "G3: 100",
  "H3: 1.9",
  "G5: 500",
  "H5: 3.4",
  "G6: 500",
  "H6: 3.6",
  "G9: from January",
  "J20: 0",
  "K20: 100",
  "M20: 500",
  "J21: 1.1",
  "K21: 1.9",
  "M21: 3.4",
  "O2: 500",
  "O3: 0",
  "O4: 2000",
  "O5: 100",
];

/** Sheet "Pieces": a list out of order, and a VLOOKUP in it for the value itself, as LibreOffice writes one. */
function pieces(): string {
  const s = new XSheet("Pieces");
  s.line(1, 1, [{ v: "Piece" }, { v: "Fee" }, null, { v: "Wanted" }, { v: "Fee" }]);
  [["tube", 6.8], ["card", 1.1], ["parcel", 3.4]].forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  s.put(2, 4, { v: "card" });
  s.put(2, 5, { f: "VLOOKUP(D2,$A$2:$B$4,2,FALSE())", v: 1.1 });
  return bookFile("Pieces.xlsx", [s]);
}

it("a lookup that ends in FALSE() is for the value itself, and its value is stored after a save that changed the fee", async () => {
  const file = pieces();
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Pieces.md");
  writeFileSync(path, readFileSync(path, "utf8").replace("card | 1.1", "card | 1.3"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toContain("E2 1.1 → 1.3");
  expect(saved.text).not.toContain("no stored value");
});

describe("a lookup of the nearest value typed new", () => {
  it.each<readonly [string, string, number | string]>([
    ["VLOOKUP over whole columns", "VLOOKUP(350,A:B,2,TRUE)", 1.9],
    ["VLOOKUP with its last argument left out", "VLOOKUP(350,$A$2:$B$90,2)", 1.9],
    ["LOOKUP over ninety rows", "LOOKUP(620,A2:A90,B2:B90)", 3.4],
    ["LOOKUP in a table of ninety rows", "LOOKUP(620,A2:B90)", 3.4],
    ["MATCH over ninety rows", "MATCH(620,A2:A90)", 3],
    ["MATCH of a value past the list", "MATCH(9000,A:A,1)", 5],
    ["MATCH of a value under the list", "MATCH(-1,A2:A90,1)", "#N/A"],
    ["the last number of a column", "LOOKUP(9.99E+307,B:B)", 6.8],
    ["the last text of a column", 'LOOKUP("zzzz",C:C)', "tube"],
    ["a text between two of the list", 'LOOKUP("mail",C2:C90,B2:B90)', 1.9],
    ["HLOOKUP over whole rows", "HLOOKUP(350,20:21,2,TRUE)", 1.9],
    ["HLOOKUP past an empty column", "HLOOKUP(700,J20:Z21,2,TRUE)", 3.4],
    ["a table with empty rows in it", "VLOOKUP(350,G2:H40,2,TRUE)", 1.9],
    ["the last of equal values, a note under the table", "VLOOKUP(500,G:H,2,TRUE)", 3.6],
    ["a value looked for that is an empty cell, read as 0", "VLOOKUP(Z1,A:B,2,TRUE)", 1.1],
    ["the value itself, 0, past empty rows", "VLOOKUP(0,G2:H40,2,FALSE)", "#N/A"],
    ["the last number of a column out of order", "LOOKUP(9.99E+307,O:O)", 100],
    ["a value every row out of order is past", "MATCH(-5,O2:O5,1)", "#N/A"],
  ])("%s", async (_, formula, value) => {
    const { values, receipt } = await typedFormulas(TABLE, [formula]);
    expect(values, receipt).toEqual([value]);
  });

  it("stores none over a list out of order, by name, but in a branch IF does not take", async () => {
    const { values, receipt } = await typedFormulas(TABLE, [
      "MATCH(300,O2:O5,1)",
      'IF(Z1="","none",MATCH(300,O2:O5,1))',
      "MATCH(300,O2:O5,0)",
      "E1+1",
    ]);
    expect(values).toEqual([null, "none", "#N/A", null]);
    expect(receipt).toMatch(/no stored value now: Sheet1!E1, Sheet1!E4 /u);
    expect(receipt).toContain("MATCH of the nearest value over O2:O5, which is not in rising order");
    expect(receipt).toContain("sort the list, or write 0 as its last argument");
  });
});

it("gives XLOOKUP's own answer for none where the next larger value would be a note under the numbers", async () => {
  const s = new XSheet("Stock");
  s.line(1, 1, [{ v: 40 }, { f: '_xlfn.XLOOKUP(A1,D2:D30,E2:E30,"none",1)', v: "large" }]);
  s.line(2, 1, [{ v: 0 }, { f: "_xlfn.XLOOKUP(A2,D2:D30,E2:E30,,-1)", v: "small" }]);
  for (const [row, size, name] of [[2, 0, "small"], [3, 20, "middle"], [5, 50, "large"]] as const)
    s.line(row, 4, [{ v: size }, { v: name }]);
  s.put(8, 4, { v: "sizes in cm" });
  const file = bookFile("Stock.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Stock.md");
  const was = readFileSync(sheet, "utf8");
  writeFileSync(sheet, was.replace("A1: 40", "A1: 70").replace("A2: 0", "A2: 30"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [b1, b2] = [1, 2].map((row) => m.model.sheets[0]?.cells.get(row, 2)?.cached);
  expect([b1, b2], `${was}\n${saved.text}`).toEqual([
    { kind: "text", s: "none" },
    { kind: "text", s: "middle" },
  ]);
});
