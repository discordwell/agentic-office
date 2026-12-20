// A row inserted among rows the same save deletes: the receipt's lines on what moved name the new row by the rows it
// takes the place of and where it now is, and each row below by its number before the save and after it. They named
// the new row after a deleted row, and gave each step's numbers: the rows below "are now 6 to 8" by the insert and
// "3 to 6" by the delete, where the file holds them at 4 to 6.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Pens and their ewes, a total row under them. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Folds.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const pens = [
    ["Hurdle", 12],
    ["Wattle", 9],
    ["Paddock", 14],
    ["Pinfold", 7],
    ["Steading", 11],
  ] as const;
  const lines = [
    "A1: Pen",
    "B1: Ewes",
    ...pens.flatMap(([name, ewes], k) => [`A${k + 2}: ${name}`, `B${k + 2}: ${ewes}`]),
    "A7: Total",
    "B7: =SUM(B2:B6)",
  ];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

it("names a row inserted among deleted rows by their place, and the rows below as the file now numbers them", async () => {
  const file = await book();
  const was = readFileSync(sheetPath(file), "utf8");
  const rows = /^3 \| Wattle .*\n4 \| Paddock .*\n/mu;
  expect(was).toMatch(rows);
  writeFileSync(sheetPath(file), was.replace(rows, "insert 1 row after 3\nA4: Fold\nB4: 5\n"));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.text).not.toContain("Not written");
  const moved = r.text.split("\n").filter((l) => l.startsWith("- Sheet1 "));
  const now = "in region A1:B6: rows 5 to 7 are now 4 to 6.";
  expect(moved).toEqual([
    expect.stringMatching(
      `^- Sheet1 1 row inserted in the place of rows 3 to 4, which this save deletes; it is now row 3, ${now}`,
    ),
    expect.stringMatching(`^- Sheet1 rows 3 to 4 deleted \\("Wattle" and "Paddock"\\), ${now}`),
  ]);
});
