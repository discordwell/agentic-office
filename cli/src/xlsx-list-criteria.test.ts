// A list in braces where COUNTIFS, SUMIFS or a lookup takes the value to match, as SUM(COUNTIFS(A2:A9,{"a","b"},…)):
// Excel works it out item by item, and such a cell is saved with what that gives, as is the same count written item by
// item.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const FINDS: readonly [string, string, number][] = [
  ["Varrow", "clear", 3],
  ["Smeel", "clear", 5],
  ["Cobbet", "clear", 2],
  ["Varrow", "held", 7],
  ["Smeel", "clear", 4],
  ["Varrow", "clear", 1],
  ["Cobbet", "held", 6],
  ["Smeel", "held", 8],
];

it("stores what a list in braces gives where a value to match is taken, item by item", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Dredges.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = FINDS.flatMap(([kind, state, n], k) => [
    `A${k + 2}: ${kind}`,
    `B${k + 2}: ${state}`,
    `C${k + 2}: ${n}`,
  ]);
  const lines = [
    "A1: Kind",
    "B1: State",
    "C1: Weight",
    ...rows,
    'E2: =SUM(COUNTIFS(A2:A9,{"Varrow","Smeel"},B2:B9,"clear")) → 4',
    'E3: =SUM(COUNTIFS(A2:A9,{"Varrow"},B2:B9,"clear"))',
    'E4: =SUM(SUMIFS(C2:C9,A2:A9,{"Varrow","Cobbet"}))',
    'E5: =SUM(VLOOKUP({"Smeel","Cobbet"},A2:C9,3,FALSE))',
    'E6: =COUNTIFS(A2:A9,"Varrow",B2:B9,"clear")+COUNTIFS(A2:A9,"Smeel",B2:B9,"clear")',
    'E7: =SUM(COUNTIFS(A2:A9,INDEX({"Varrow","Smeel"},2),B2:B9,"clear"))',
  ];
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `# Sheet1\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = [2, 3, 4, 5, 6, 7].map((row) => {
    const v = m.model.sheets[0]?.cells.get(row, 5)?.cached;
    return v?.kind === "number" ? v.n : "(none)";
  });
  expect(values).toEqual([4, 2, 19, 7, 4, 2]);
  expect(saved.text).not.toContain("no stored value");
});
