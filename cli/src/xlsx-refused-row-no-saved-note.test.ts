// A `+ |` row the save does not write gets no note that its formula was saved as anything: the note on how its formula
// reads a row number, "(saved as =B4*2 in B4)", stood under "Also:" beside the refusal of the very row.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Pens, their ewes, C each pen's hurdles, =B*3, and a total row. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Folds.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const pens = [
    ["Hurdle", 12],
    ["Wattle", 9],
    ["Paddock", 14],
    ["Pinfold", 7],
  ] as const;
  const lines = [
    "A1: Pen",
    "B1: Ewes",
    "C1: Hurdles",
    ...pens.flatMap(([name, ewes], k) => [`A${k + 2}: ${name}`, `B${k + 2}: ${ewes}`]),
    "C2:C5: =B2*3",
    "A6: Total",
    "B6: =SUM(B2:B5)",
  ];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

it("says nothing of a refused new row's formula as saved", async () => {
  const file = await book();
  const was = readFileSync(sheetPath(file), "utf8");
  const wattle = /^3 \| Wattle .*\n/mu;
  expect(was).toMatch(wattle);
  // B4 is the new row's own cell: its formula reads itself, and the row is refused.
  writeFileSync(sheetPath(file), was.replace(wattle, "$&+ | Lambing | =B4*2 | 7\n"));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.text).toContain("Not written");
  expect(r.text).toMatch(/line 7: 1 row inserted after row 3: not written/u);
  expect(r.text).not.toContain("saved as");
});
