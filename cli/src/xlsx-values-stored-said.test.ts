// A save that writes a formula, or a value formulas read, says that each of them is worked out and its value is in the
// file, so that nobody is told to recalculate it first; formulas left for Excel to work out are named beside. A save
// that touches no formula's value says nothing of them.
import { appendFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const STORED = "Every formula this save wrote or changed is worked out, its value stored in the file";

let file = "";
const sheet = (): string => join(`${file}.ao`, "sheets", "Sheet1.md");
const save = async (): Promise<string> => (await runAo(["save", file], NO_RENDERER)).text;
beforeEach(async () => {
  file = written("Loads.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  appendFileSync(sheet(), "A1: Pier\nB1: Loads\nA2: North\nB2: 4\nA3: South\nB3: 6\n");
});

/** The formula cells of the file with no value stored. */
function empty(): number {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((row) => s.cells.row(row)));
  return cells.filter((c) => c.formula !== null && c.cached === null).length;
}

it("says so of the formulas a save writes, and of those that read a value it writes", async () => {
  appendFileSync(sheet(), "B4: =SUM(B2:B3)\n");
  expect(await save()).toContain(`${STORED}.`);
  writeFileSync(sheet(), readFileSync(sheet(), "utf8").replace("| 6", "| 7"));
  expect(await save()).toContain(`${STORED}.`);
  expect(empty()).toBe(0);
});

it("names the formulas left for Excel to work out, at the save that writes them and at the next", async () => {
  appendFileSync(sheet(), 'B4: =SUM(B2:B3)\nD2: =TEXT(B2,"0-00")\n');
  const first = await save();
  expect(first).toContain("1 formula cell holds no stored value now: Sheet1!D2");
  expect(first).toContain("Every other formula this save wrote or changed is worked out, its value stored in the file.");
  expect(empty()).toBe(1);
  appendFileSync(sheet(), "B5: =MAX(B2:B3)\n");
  expect(await save()).toContain(`${STORED}; Sheet1!D2 is left for Excel to work out when it opens the file, as before.`);
});

it("says nothing of them where a save changes no formula and no value one reads", async () => {
  expect(await save()).not.toContain("worked out");
  appendFileSync(sheet(), "B4: =SUM(B2:B3)\n");
  await save();
  appendFileSync(sheet(), "A6: Weighed at the gate\n");
  expect(await save()).not.toContain("worked out");
});
