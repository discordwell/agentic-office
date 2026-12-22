// A save takes out a row that another sheet looks up, as of two rows for one customer, and the look-ups show #N/A:
// the end of the work names the keys to write, those of the rows that stayed, and not the formulas, which are right.
// A key whose row has none of its name left is named too; once the keys are written nothing is said.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, { PATH: "" });
const KEEPERS = [
  { v: 1, name: "Ada Quill" },
  { v: 2, name: "Ada QUILL" },
  { v: 3, name: "Bo Marsh" },
  { v: 4, name: "Cy Thrale" },
];

/** Keepers by number, two of them one person, and hives that look their keeper's name up by it. */
async function opened(keys: readonly number[], lookup: (row: number) => string): Promise<string> {
  const [keepers, hives] = [new XSheet("Keepers"), new XSheet("Hives")];
  for (const s of [keepers, hives]) s.cols.push({ min: 1, max: 3, width: 16 });
  keepers.line(1, 1, [{ v: "No" }, { v: "Keeper" }]);
  KEEPERS.forEach((k, i) => keepers.line(i + 2, 1, [{ v: k.v }, { v: k.name }]));
  hives.line(1, 1, [{ v: "Hive" }, { v: "No" }, { v: "Keeper" }]);
  keys.forEach((key, i) => hives.line(i + 2, 1, [{ v: `H${i}` }, { v: key }, { f: lookup(i + 2), v: KEEPERS[key - 1]?.name ?? "" }]));
  const file = bookFile("Hives.xlsx", [keepers, hives]);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
async function save(file: string, sheet: string, edit: (lines: string[]) => string[]): Promise<void> {
  const path = join(`${file}.ao`, "sheets", `${sheet}.md`);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  const out = await ao("save", file);
  expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
}
const without =
  (...names: string[]) =>
  (ls: string[]): string[] =>
    ls.filter((l) => !names.some((n) => l.includes(n)));
const handed = async (file: string): Promise<string[]> =>
  (await ao("close", file)).text.split("\n").filter((l) => l.startsWith("- "));

it.each([
  ["VLOOKUP", (r: number) => `VLOOKUP(B${r},Keepers!$A$2:$B$5,2,FALSE)`],
  ["INDEX and MATCH", (r: number) => `INDEX(Keepers!$B$2:$B$5,MATCH(B${r},Keepers!$A$2:$A$5,0))`],
])("names the key of the row that stayed, and nothing once it is written: %s", async (_, lookup) => {
  const file = await opened([1, 3], lookup);
  await save(file, "Keepers", without("Ada Quill"));
  expect(await handed(file)).toEqual([
    '- sheet "Hives", C2: shows #N/A in place of a value, as a save took the row it looks up out of sheet "Keepers". In sheets/Hives.md write 2 for 1 in B2 ("2 | Ada QUILL" stayed).',
  ]);
  await save(file, "Hives", (ls) => ls.map((l) => l.replace(/^(2 \| H0 \| )1\b/u, "$12").replace(/^B2: 1$/u, "B2: 2")));
  expect(await handed(file)).toEqual([]);
});

it("names several cells by their keys, and the key whose row left none of its name", async () => {
  const file = await opened([1, 3, 1, 4], (r) => `VLOOKUP(B${r},Keepers!$A$2:$B$5,2,FALSE)`);
  await save(file, "Keepers", without("Ada Quill", "Bo Marsh"));
  expect(await handed(file)).toEqual([
    '- sheet "Hives", C2, C3, C4: show #N/A in place of a value, as a save took the rows they look up out of sheet "Keepers". In sheets/Hives.md write 2 for 1 in B2, B4 ("2 | Ada QUILL" stayed). No row of the name stayed for 3 in B3 ("3 | Bo Marsh"): put the row back, or have the formula show words there, as =IFNA(…, "not on the list").',
  ]);
});

it("names a key typed that the list never held, and leaves an error of another kind to its formula", async () => {
  const file = await opened([3, 4], (r) => `VLOOKUP(B${r},Keepers!$A$2:$B$5,2,FALSE)`);
  await save(file, "Hives", (ls) => ls.map((l) => l.replace(/^(3 \| H1 \| )4\b/u, "$19").replace(/^B3: 4$/u, "B3: 9")));
  expect(await handed(file)).toEqual([
    '- sheet "Hives", C3: shows #N/A in place of a value, as what it looks up is not in sheet "Keepers". In sheets/Hives.md write what A2:A5 of that sheet holds in place of 9 in B3, or add the row there.',
  ]);
  const other = await opened([3, 4], (r) => `VLOOKUP(B${r},Keepers!$A$2:$B$5,2,FALSE)`);
  await save(other, "Hives", (ls) => [...ls.join("\n").trimEnd().split("\n"), "E2: =NA()", ""]);
  expect(await handed(other)).toEqual([expect.stringMatching(/E2: shows #N\/A in place of a value\. .*mend the formula of E2/u)]);
});
