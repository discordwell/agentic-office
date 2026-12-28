// Words that begin right where the figures left of them end read as one with them on paper, "35%Every leaver". A sheet
// a save makes gets a step of indent there, its header too; on a sheet that held cells the receipt says the line.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** A new workbook's folder. */
async function made(name: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), name);
  expect((await runAo(["new", file], COMMAND_ENV)).exit).toBe(0);
  return file;
}

const inFolder = (file: string, path: string): string => join(`${file}.ao`, path);
const add = (file: string, path: string, lines: string): void => {
  const at = inFolder(file, path);
  writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n${lines}`);
};

/** The indents of a column's cells in the saved file, by row. */
function indents(file: string, col: number, sheet = 0): Record<number, number> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[sheet];
  const rows = (s?.cells.rowNumbers() ?? []).filter((r) => s?.cells.get(r, col) !== undefined);
  return Object.fromEntries(
    rows.map((r) => [r, m.model.styles.classOf(s?.cells.get(r, col)?.xf ?? (0 as never))?.align.indent ?? 0]),
  );
}

const PONDS = `A1: Ponds by depth
A3: Pond
B3: Fish
C3: Clear
D3: Remark
A4: Mill
B4: 40
C4: 35%
D4: Dredged in spring
A5: Quarry
B5: 12
C5: 80%
A6: Priory
B6: 7
C6: 55%
D6: Lilies cover half
A8: Common to all
B8: Value
D8: Remark
A9: Visits a year
B9: 4
D9: One a season
D11: A line alone on its row
`;

it("sets in the text column of a new sheet that begins where the figures end, its header and its other tables too", async () => {
  const file = await made("Ponds.xlsx");
  writeFileSync(inFolder(file, "sheets/Sheet1.md"), PONDS);
  add(file, "format.md", "widths: A 18 · B:C 10 · D 24\nA3:D3: bold · fill D9E1F2\nB3:C3: align right\n");

  const saved = await runAo(["save", file], COMMAND_ENV);

  expect(saved.exit).toBe(0);
  expect(indents(file, 4)).toEqual({ 3: 1, 4: 1, 5: 1, 6: 1, 8: 1, 9: 1, 11: 0 });
  expect([indents(file, 1), indents(file, 2)].flatMap((x) => Object.values(x)).every((n) => n === 0)).toBe(true);
  const said = saved.text.split("\n").filter((l) => /indent 1/u.test(l));
  expect(said).toHaveLength(1);
  expect(said[0]).toMatch(/^- Sheet1!D3:D6, Sheet1!D8:D9 set in a step, `indent 1` in format\.md/u);
  expect(saved.text).not.toContain("unlike the rest");
  expect(readFileSync(inFolder(file, "format.md"), "utf8")).toMatch(/^D3: bold · fill D9E1F2 · align left · indent 1$/mu);
});

it("widens the column where a text that showed whole would be cut off by its indent", async () => {
  const file = await made("Weirs.xlsx");
  writeFileSync(
    inFolder(file, "sheets/Sheet1.md"),
    "A1: Metres\nB1: Weir\nC1: Built\nA2: 12\nB2: Longmeadow\nC2: 1904\nA3: 9\nB3: Priors\nC3: 1911\n",
  );
  add(file, "format.md", "widths: B 12\n");
  const saved = await runAo(["save", file], COMMAND_ENV);
  expect(indents(file, 2)).toEqual({ 1: 1, 2: 1, 3: 1 });
  expect(saved.text).not.toContain("Cut off in print");
  const width = /^widths: .*\bB (\d+)/mu.exec(readFileSync(inFolder(file, "format.md"), "utf8"))?.[1];
  expect(Number(width)).toBeGreaterThan(12);
});

it("leaves words that stand off the figures already, and a column of text that meets one number", async () => {
  const file = await made("Jetties.xlsx");
  writeFileSync(
    inFolder(file, "sheets/Sheet1.md"),
    "A1: Jetty\nB1: Length\nC1: State\nD1: Berth\nE1: Holder\nA2: East\nB2: 30\nC2: Sound\nD2: K1\nE2: Ferry\nA3: West\nB3: 22\nC3: Worn\nD3: K2\nE3: Rowers\nA4: Quay\nB4: 18\nC4: Sound\nD4: 7\nE4: Anglers\n",
  );
  add(file, "format.md", "C1:C4: align center\n");
  const saved = await runAo(["save", file], COMMAND_ENV);
  expect([...Object.values(indents(file, 3)), ...Object.values(indents(file, 5))].every((n) => n === 0)).toBe(true);
  expect(saved.text).not.toContain("indent 1");
});

it("says the line to write where the save adds such a column to a sheet that held cells, and changes nothing itself", async () => {
  const s = new XSheet("Lofts");
  s.line(1, 1, [{ v: "Loft" }, { v: "Doves" }]);
  s.line(2, 1, [{ v: "North" }, { v: 14 }]);
  s.line(3, 1, [{ v: "South" }, { v: 9 }]);
  const file = bookFile("Lofts.xlsx", [s]);
  await runAo(["open", file], COMMAND_ENV);
  add(file, "sheets/Lofts.md", "C1: Keeper\nC2: Miller\nC3: Smith\n");
  const saved = await runAo(["save", file], COMMAND_ENV);
  expect(indents(file, 3)).toEqual({ 1: 0, 2: 0, 3: 0 });
  expect(saved.text).toMatch(/^- Lofts column C begins right where the figures of column B end, .*write `C1:C3: indent 1` under ## Lofts in format\.md$/mu);

  add(file, "format.md", "C1:C3: indent 1\n");
  await runAo(["save", file], COMMAND_ENV);
  expect(indents(file, 3)).toEqual({ 1: 1, 2: 1, 3: 1 });
});

it("says nothing of columns that met so before the save", async () => {
  const s = new XSheet("Kites");
  s.line(1, 1, [{ v: "Metres" }, { v: "Kite" }]);
  s.line(2, 1, [{ v: 14 }, { v: "Red" }]);
  s.line(3, 1, [{ v: 9 }, { v: "Blue" }]);
  const file = bookFile("Kites.xlsx", [s]);
  await runAo(["open", file], COMMAND_ENV);
  add(file, "sheets/Kites.md", "A4: 21\nB4: Green\n");
  const saved = await runAo(["save", file], COMMAND_ENV);
  expect(saved.exit).toBe(0);
  expect(indents(file, 2)).toEqual({ 1: 0, 2: 0, 3: 0, 4: 0 });
  expect(saved.text).not.toContain("indent 1");
});
