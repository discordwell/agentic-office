// IF whose result is a range, handed whole to a function that takes one, as INDEX(IF(E1="Brisk",B1:B3,C1:C3),2):
// Excel hands the range on, while the engine reads one cell of it or gives #VALUE!. Such a cell is stored with no value
// and the receipt names it, never with the engine's error or wrong number; CHOOSE, which the engine hands on, and an IF
// read as one cell keep their values. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Column F's cells 1 to `n` of the saved sheet: each one's stored value, "none", or its error. */
function stored(file: string, n: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return Array.from({ length: n }, (_, k) => {
    const v = m.model.sheets[0]?.cells.get(k + 1, 6)?.cached;
    return v == null ? "none" : v.kind === "number" ? String(v.n) : v.kind === "error" ? v.e : v.kind;
  });
}

describe("IF giving a range whole to a function", () => {
  it("is stored with no value and named, where CHOOSE and an IF read as one cell keep theirs", async () => {
    const file = join(dirname(written("seed.txt", new Uint8Array())), "Barges.xlsx");
    expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
    const table = ["A1: 1", "B1: 2.5", "C1: 1.75", "A2: 5", "B2: 4", "C2: 3", "A3: 10", "B3: 6.5", "C3: 5.25"];
    const lines = [
      ...table,
      "E1: Brisk",
      'F1: =INDEX(IF(E1="Brisk",B1:B3,C1:C3),COUNTIF(A1:A3,"<"&4)+1)',
      'F2: =SUM(IF(E1="Brisk",B1:B3,C1:C3))',
      'F3: =MATCH(4,IF(E1="Brisk",B1:B3,C1:C3),0)',
      'F4: =OFFSET(IF(E1="Brisk",B1,C1),1,0)',
      'F5: =INDEX(CHOOSE(IF(E1="Brisk",1,2),B1:B3,C1:C3),2)',
      'F6: =SUM(IF(E1="Brisk",B1,C1))',
      'F7: =IF(E1="Brisk",B6:B8,C6:C8)',
    ];
    writeFileSync(sheetPath(file), `${[...lines, "B7: 8", "C7: 9"].join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/4 formula cells hold no stored value now: Sheet1!F1:F4 \(/u);
    expect(saved.text).toMatch(/IF giving a range whole, which IronCalc works out as one cell or #VALUE!/u);
    expect(saved.text).not.toMatch(/Cells that now show an error/u);
    expect(stored(file, 7)).toEqual(["none", "none", "none", "none", "4", "2.5", "8"]);
  });
});
