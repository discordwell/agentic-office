// A formula with a branch ao leaves for Excel, as TEXT with a code it does not work out, CELL, a function the engine
// lacks or TEXT with its code in a cell. Excel works out only the branch the formula takes, so where another is taken
// the cell stores its value, and a cell that reads it stores its own. Where the branch itself is taken the cell holds
// no stored value, whatever stands around it, and a later save that turns the condition turns that too.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** A2 is over 0 and A3 is 0; B2 holds a day, C2 a code for TEXT, D2 an error, B9 nothing. */
const CELLS = ["A1: Coil", "A2: 3", "A3: 0", "B2: 2027-04-09", "C2: 0.0", "D2: =1/0"];

const LONG = 'TEXT(B2,"[$-409]mmmm d, yyyy")';
const FORMAT = 'CELL("format",B2)';

describe("a branch ao leaves for Excel, not taken", () => {
  it.each([
    ["a long date code", `IF(A2>0,"reeled",${LONG})`, "reeled"],
    ["CELL", `IF(A2>0,"reeled",${FORMAT})`, "reeled"],
    ["a function the engine lacks", 'IF(A2>0,"reeled",WEBSERVICE("https://example.com"))', "reeled"],
    ["TEXT with its code in a cell", 'IF(A2>0,"reeled",TEXT(A2,C2))', "reeled"],
    ["the first branch", `IF(A3>0,${LONG},A2*2)`, 6],
    ["one in a nested IF", `IF(A3>0,${FORMAT},IF(A2>0,"reeled",${LONG}))`, "reeled"],
    ["what IFERROR gives for an error", `IFERROR(A2/2,${LONG})`, 1.5],
    ["what IFNA gives for #N/A", `IFNA(A2*2,${FORMAT})`, 6],
    ["IFS, CHOOSE and SWITCH", `IFS(A2>9,${LONG},A2>0,"reeled")&CHOOSE(1,"-",${FORMAT})&SWITCH(A2,1,${LONG},3,"slack",${FORMAT})`, "reeled-slack"],
    ["inside other functions", `UPPER(TRIM(IF(A2>0," reeled ",${LONG})))&" "&ROUND(IF(A2>0,2.25,${FORMAT}),1)`, "REELED 2.3"],
    ["inside IFERROR", `IFERROR(IF(A2>0,"reeled",${LONG}),"")`, "reeled"],
    ["beside an error IFERROR takes", `IFERROR(IF(A2>0,D2,${LONG}),"cut")`, "cut"],
  ])("stores the value of the one taken: %s", async (_, formula, value) => {
    const { values, receipt } = await typedFormulas(CELLS, [formula, "E1"]);
    expect(values, receipt).toEqual([value, value]);
    expect(receipt).not.toContain("no stored value");
  });
});

describe("a branch ao leaves for Excel, taken", () => {
  it.each([
    ["by IF", `IF(A3>0,"reeled",${LONG})`, "TEXT with the date code"],
    ["by IFERROR for an error", `IFERROR(D2,${FORMAT})`, "CELL or INFO"],
    ["inside IFERROR", `IFERROR(IF(A3>0,"reeled",${LONG}),"")`, "TEXT with the date code"],
    ["inside ISERROR", `IF(ISERROR(IF(A3>0,"reeled",${FORMAT})),"cut","whole")`, "CELL or INFO"],
    ["inside a sum", `SUM(2,IF(A3>0,1,CELL("row",B2)))`, "CELL or INFO"],
  ])("leaves the cell and its reader with no stored value, and names the cause: %s", async (_, formula, cause) => {
    const { values, receipt } = await typedFormulas(CELLS, [formula, "E1"]);
    expect(values, receipt).toEqual([null, null]);
    expect(receipt).toMatch(/^2 formula cells hold no stored value now: Sheet1!E1:E2 /mu);
    expect(receipt).toContain(cause);
  });

  it("leaves a formula that takes no branch with no stored value, as before", async () => {
    const { values } = await typedFormulas(CELLS, [`IF(A2>0,"reeled","slack")&${FORMAT}`, `IF(${FORMAT}="G","reeled","slack")`]);
    expect(values).toEqual([null, null]);
  });
});

describe("a day before March 1900 that ao leaves for Excel, inside a function that hides an error", () => {
  it("is not taken for an error: the cell holds no stored value, where IFERROR's other value was stored", async () => {
    const { values, receipt } = await typedFormulas(CELLS, ['IFERROR(EDATE(B9,1),"none")', 'IF(ISNUMBER(EDATE(B9,1)),"dated","none")', 'IFERROR(EDATE(B2,1),"none")']);
    expect(values, receipt).toEqual([null, null, 46516]);
    expect(receipt).toContain("EDATE of an empty cell");
  });

  it("is not taken for one among several days worked out one by one either", async () => {
    const days = [...CELLS, "B3: 2027-05-09", "B4: 2027-06-09"];
    const { values, receipt } = await typedFormulas(days, ["SUMPRODUCT(IFERROR(EDATE(+B4:B5,1),0))", "SUMPRODUCT(ISNUMBER(EDATE(+B4:B5,1))*1)", "SUMPRODUCT(IFERROR(EDATE(+B3:B4,1),0))"]);
    expect(values, receipt).toEqual([null, null, 93124]);
  });
});

describe("a later save that changes what the formula reads", () => {
  /** `lines` saved into a new workbook, then the sheet edited and saved again: columns E and F of rows 2 and 3 after each. */
  async function twice(lines: readonly string[], edit: (text: string) => string): Promise<unknown[][]> {
    const file = join(dirname(written("seed.txt", new Uint8Array())), "Cordage.xlsx");
    await runAo(["new", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
    const save = async (to: (text: string) => string): Promise<unknown[]> => {
      writeFileSync(sheet, to(readFileSync(sheet, "utf8")));
      const saved = await runAo(["save", file], NO_RENDERER);
      expect(saved.exit, saved.text).toBe(0);
      const m = modelOf(new Uint8Array(readFileSync(file)));
      if (typeof m === "string") throw new Error(m);
      return [2, 3].flatMap((row) =>
        [5, 6].map((col) => {
          const v = m.model.sheets[0]?.cells.get(row, col)?.cached ?? null;
          return v?.kind === "text" ? v.s : v?.kind === "number" ? v.n : v;
        }),
      );
    };
    return [await save((t) => `${t}\n${lines.join("\n")}\n`), await save(edit)];
  }

  it("stores the value where the branch is no longer taken, and takes it out where it now is", async () => {
    const rows = [2, 3].flatMap((r) => [`E${r}: =IF(A${r}>0,"reeled",TEXT(B2,"[$-409]mmmm d, yyyy"))`, `F${r}: =E${r}&"!"`]);
    const turned = await twice(["A1: Coil", "A2: 3", "A3: 0", "B2: 2027-04-09", ...rows], (t) => t.replace("A2: 3", "A2: 0").replace("A3: 0", "A3: 5"));
    expect(turned).toEqual([["reeled", "reeled!", null, null], [null, null, "reeled", "reeled!"]]);
  });

  it("stores the day counted from a cell that was empty, and the place found in a list that was out of order", async () => {
    const lines = ["A1: Coil", "A2: 10", "A3: 50", "A4: 30", "E2: =EDATE(B2,1)", "F2: =E2+1", "E3: =MATCH(40,A2:A4,1)", "F3: =E3*10"];
    const filled = await twice(lines, (t) => `${t.replace("A3: 50", "A3: 30").replace("A4: 30", "A4: 50").trimEnd()}\nB2: 2027-04-09\n`);
    expect(filled).toEqual([[null, null, null, null], [46516, 46517, 2, 20]]);
  });
});
