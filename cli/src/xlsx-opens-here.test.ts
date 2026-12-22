// The sheet a workbook opens on: book.md says it on that sheet's line, a line with the words on another sheet's opens
// the file there, and a save that adds a sheet says once on which sheet the file opens.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const save = (file: string) => runAo(["save", file], NO_RENDERER);
const bookFile = (file: string): string => join(`${file}.ao`, "book.md");
/** The sheets' lines, without how a new sheet is set to print. */
const bookOf = (file: string): string[] =>
  readFileSync(bookFile(file), "utf8").replaceAll(" · one page wide", "").split("\n").slice(1, -1);
const setBook = (file: string, ...lines: string[]): void => writeFileSync(bookFile(file), `${lines.join("\n")}\n`);
const addSheet = (file: string, name: string): void =>
  writeFileSync(join(`${file}.ao`, `sheets/${name}.md`), "1 | Field | Sheaves\n2 | Winnow | 12\n");

function partOf(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const read = partXml(opened.doc, name as PartName);
  return read?.ok === true ? read.xml.text : "";
}
/** The name of the sheet activeTab counts to, and how many sheets are selected. */
function opensOn(file: string): { readonly sheet: string | undefined; readonly selected: number } {
  const book = partOf(file, "/xl/workbook.xml");
  const names = [...book.matchAll(/<sheet name="([^"]+)"/gu)].map((m) => m[1]);
  const parts = ["sheet1", "sheet2", "sheet3", "sheet4"].map((s) => partOf(file, `/xl/worksheets/${s}.xml`));
  return {
    sheet: names[Number(/activeTab="(\d+)"/u.exec(book)?.[1] ?? 0)],
    selected: parts.filter((p) => p.includes('tabSelected="1"')).length,
  };
}

/** A workbook of the sheets named, each of which holds rows. */
async function workbook(...names: string[]) {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Reckoning.xlsx");
  await runAo(["new", file], NO_RENDERER);
  for (const n of names) addSheet(file, n);
  setBook(file, ...names.map((n, k) => `${k + 1}. ${n}`));
  const made = await save(file);
  expect(made.exit, made.text).toBe(0);
  return { file, text: made.text };
}

it("says it on the sheet's line, and not in a workbook of one sheet", async () => {
  const two = await workbook("Tithe", "Garner");
  expect(bookOf(two.file)).toEqual(["1. Tithe · opens here", "2. Garner"]);
  const one = await workbook("Tithe");
  expect(bookOf(one.file)).toEqual(["1. Tithe"]);
});

it.each([
  ["opens here", true],
  ["opens here", false],
  ["the file opens here", true],
  ["opens on this sheet", true],
  ["active sheet", true],
])("opens on the sheet whose line says `%s`, the word left on the other's line: %s", async (words, left) => {
  const { file } = await workbook("Tithe", "Garner");
  setBook(file, `1. Tithe${left ? " · opens here" : ""}`, `2. Garner · ${words}`);
  const { exit, text } = await save(file);
  expect(exit, text).toBe(0);
  expect(opensOn(file)).toEqual({ sheet: "Garner", selected: 1 });
  expect(partOf(file, "/xl/worksheets/sheet3.xml") + partOf(file, "/xl/worksheets/sheet2.xml")).toContain('tabSelected="1"');
  expect(bookOf(file)).toEqual(["1. Tithe", "2. Garner · opens here"]);
});

it("says once, on a save that adds a sheet, where the file opens and what opens it on the new one", async () => {
  const made = await workbook("Tithe", "Garner");
  expect(made.text).not.toContain("the file opens on");
  const { file } = made;
  addSheet(file, "Tally");
  const added = await save(file);
  expect(added.exit, added.text).toBe(0);
  expect(added.text).toContain(
    "the file opens on Tithe, as before: ` · opens here` at the end of the line of Tally in book.md opens it there",
  );
  expect(opensOn(file)).toEqual({ sheet: "Tithe", selected: 1 });
  expect(bookOf(file)).toEqual(["1. Tithe · opens here", "2. Garner", "3. Tally"]);
  setBook(file, "1. Tithe · opens here", "2. Garner", "3. Tally · opens here");
  const opened = await save(file);
  expect(opened.exit, opened.text).toBe(0);
  expect(opened.text).not.toContain("the file opens on");
  expect(opensOn(file)).toEqual({ sheet: "Tally", selected: 1 });
});

it("opens on a sheet the same save adds, first among the tabs or last", async () => {
  for (const at of [0, 2]) {
    const { file } = await workbook("Tithe", "Garner");
    addSheet(file, "Tally");
    const lines = ["Tithe · opens here", "Garner"].toSpliced(at, 0, "Tally · opens here");
    setBook(file, ...lines);
    const { exit, text } = await save(file);
    expect(exit, text).toBe(0);
    expect(text).not.toContain("the file opens on");
    expect(opensOn(file)).toEqual({ sheet: "Tally", selected: 1 });
    expect(bookOf(file)[at]).toBe(`${at + 1}. Tally · opens here`);
  }
});

it("opens on a sheet it shows again while it hides or deletes the one it opened on", async () => {
  const { file } = await workbook("Tithe", "Garner", "Tally");
  setBook(file, "1. Tithe", "2. Garner · hidden", "3. Tally");
  expect((await save(file)).exit).toBe(0);
  setBook(file, "1. Tithe · hidden", "2. Garner · opens here", "3. Tally");
  const hid = await save(file);
  expect(hid.exit, hid.text).toBe(0);
  expect(opensOn(file)).toEqual({ sheet: "Garner", selected: 1 });
  expect(bookOf(file)).toEqual(["1. Tithe · hidden", "2. Garner · opens here", "3. Tally"]);
  setBook(file, "1. Tithe · hidden", "3. Tally · opens here");
  const gone = await save(file);
  expect(existsSync(join(`${file}.ao`, "sheets/Garner.md")), gone.text).toBe(false);
  expect(opensOn(file)).toEqual({ sheet: "Tally", selected: 1 });
});

it("refuses the words on a hidden sheet's line, on a second line, and taken off with no other to open on", async () => {
  const { file } = await workbook("Tithe", "Garner", "Tally");
  setBook(file, "1. Tithe · opens here", "2. Garner · hidden · opens here", "3. Tally");
  const hidden = await save(file);
  expect(hidden.text).toContain("Garner is hidden, and a file opens on a sheet that shows");
  expect(opensOn(file).sheet).toBe("Tithe");
  setBook(file, "1. Tithe · opens here", "2. Garner · opens here", "3. Tally · opens here");
  const twice = await save(file);
  expect(twice.text).toContain("a file opens on one sheet, and another line asks for it too");
  expect(opensOn(file).sheet).toBe("Garner");
  setBook(file, "1. Tithe", "2. Garner", "3. Tally");
  const off = await save(file);
  expect(off.exit).not.toBe(0);
  expect(off.text).toContain("so this one still opens on Garner: write ` · opens here` at the end of the line of the sheet");
  expect(opensOn(file).sheet).toBe("Garner");
});

it("opens on a copy that its line asks for, and on the first where it asks for nothing", async () => {
  const asked = await workbook("Tithe", "Garner");
  setBook(asked.file, "1. Tithe · opens here", "Tally · copy of Tithe · opens here", "2. Garner");
  const opened = await save(asked.file);
  expect(opened.exit, opened.text).toBe(0);
  expect(opensOn(asked.file)).toEqual({ sheet: "Tally", selected: 1 });
  const one = await workbook("Tithe");
  setBook(one.file, "1. Tithe · one page wide", "Tally · copy of Tithe");
  const kept = await save(one.file);
  expect(kept.exit, kept.text).toBe(0);
  expect(kept.text).toContain("1 change written");
  expect(kept.text).toContain("the file opens on Tithe, as before: ` · opens here` at the end of the line of Tally");
  expect(bookOf(one.file)).toEqual(["1. Tithe · opens here", "2. Tally"]);
});
