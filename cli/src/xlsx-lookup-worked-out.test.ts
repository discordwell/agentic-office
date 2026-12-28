// LOOKUP over a list the formula works out: Excel passes over the list's errors and gives the last row that matches,
// where the engine searches the list as sorted and gives #N/A or another row's value. Conditions over cells,
// LOOKUP(2,1/(A2:A6="jute"),B2:B6), are handed to it as the last row that holds them, and so is a LOOKUP over cells; a
// cell with any other list is saved with no stored value, and the receipt says so once.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const BALES: readonly [string, number][] = [
  ["flax", 10],
  ["hemp", 20],
  ["jute", 30],
  ["sisal", 40],
  ["ramie", 50],
];

/** The value stored in each cell of column D from its second row on, and the receipt of the save that wrote these. */
async function stored(bales: readonly [string, number][], formulas: readonly string[]): Promise<{ values: (string | number)[]; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Bales.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = ["A1: kind", "B1: weight", ...bales.flatMap(([kind, n], k) => [`A${k + 2}: ${kind}`, `B${k + 2}: ${n}`]), ...formulas.map((f, k) => `D${k + 2}: =${f}`)];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `# Sheet1\n${lines.join("\n")}\n`);
  const { text } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = formulas.map((_, k) => {
    const v = m.model.sheets[0]?.cells.get(k + 2, 4)?.cached;
    return v === null || v === undefined ? "(none)" : v.kind === "number" ? v.n : v.kind === "text" ? v.s : v.kind === "error" ? v.e : v.kind;
  });
  return { values, text };
}

it("gives the last row that holds conditions over cells, as Excel does", async () => {
  const { values, text } = await stored([...BALES, ["Jute", 5], ["hemp", 7]], [
    'LOOKUP(2,1/($A$2:$A$8="jute"),$B$2:$B$8)',
    'LOOKUP(2,1/(($A$2:$A$8="hemp")*($B$2:$B$8>=20)),$B$2:$B$8)',
    'LOOKUP(2,1/(($A$2:$A$8="flax")+($A$2:$A$8="ramie")),$A$2:$A$8)&"!"',
    'LOOKUP(9.99E+307,1/($B$2:$B$8<=B4),$A$2:$A$8)',
    'LOOKUP(2,1/($A$2:$A$8="coir"),$B$2:$B$8)',
  ]);
  expect(values).toEqual([5, 20, "ramie!", "hemp", "#N/A"]);
  expect(text).not.toContain("no stored value");
});

it("stores no value for a LOOKUP over any other list it works out, and says so once", async () => {
  const { values, text } = await stored(BALES, [
    'LOOKUP(2,1/EXACT($A$2:$A$6,"sisal"),$B$2:$B$6)',
    'LOOKUP(2,1/(EXACT($A$2:$A$6,"hemp")+($A$2:$A$6="ramie")),$B$2:$B$6)',
    'LOOKUP(2,1/EXACT($A$2:$A$6,"flax"),$B$2:$B$6)+1',
    "LOOKUP(35,$B$2:$B$6,$A$2:$A$6)",
    "LOOKUP(35,$B$2:$B$6)",
    'LOOKUP(2,{1,2,3},{"a","b","c"})',
  ]);
  expect(values).toEqual(["(none)", "(none)", "(none)", "jute", 30, "b"]);
  expect(text).toMatch(/3 formula cells hold no stored value now: Sheet1!D2:D4 /u);
  expect(text).toContain("LOOKUP over a list the formula works out");
  expect(text).not.toContain("Cells that now show an error");
});
