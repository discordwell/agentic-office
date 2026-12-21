// LOOKUP over a list the formula works out, as LOOKUP(2,1/(A2:A6="jute"),B2:B6): Excel passes over the list's errors
// and gives the last row that matches, where the engine searches the list as sorted and gives #N/A or another row's
// value. Such a cell is saved with no stored value and the receipt says so once; a LOOKUP over cells is stored.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const BALES: readonly [string, number][] = [
  ["flax", 10],
  ["hemp", 20],
  ["jute", 30],
  ["sisal", 40],
  ["ramie", 50],
];

it("stores no value for a LOOKUP over a list it works out, and says so once", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Bales.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = [
    "A1: kind",
    "B1: weight",
    ...BALES.flatMap(([kind, n], k) => [`A${k + 2}: ${kind}`, `B${k + 2}: ${n}`]),
    'D2: =LOOKUP(2,1/($A$2:$A$6="sisal"),$B$2:$B$6)',
    'D3: =LOOKUP(2,1/(($A$2:$A$6="hemp")+($A$2:$A$6="ramie")),$B$2:$B$6)',
    'D4: =LOOKUP(2,1/($A$2:$A$6="flax"),$B$2:$B$6)+1',
    "D5: =LOOKUP(35,$B$2:$B$6,$A$2:$A$6)",
    "D6: =LOOKUP(35,$B$2:$B$6)",
    'D7: =LOOKUP(2,{1,2,3},{"a","b","c"})',
  ];
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `# Sheet1\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = [2, 3, 4, 5, 6, 7].map((row) => {
    const v = m.model.sheets[0]?.cells.get(row, 4)?.cached;
    return v === null || v === undefined ? "(none)" : v.kind === "number" ? v.n : v.kind === "text" ? v.s : v.kind;
  });
  expect(values).toEqual(["(none)", "(none)", "(none)", "jute", 30, "b"]);
  expect(saved.text).toMatch(/3 formula cells hold no stored value now: Sheet1!D2:D4 /u);
  expect(saved.text).toContain("LOOKUP over a list the formula works out");
  expect(saved.text).not.toContain("Cells that now show an error");
});
