// A cell's link in a workbook's folder: a line under its row, `  link on B2: https://…`, which a save adds, changes and
// takes off, and words typed in a cell as [words](https://…), which go in as Excel holds them: the words in the cell, the
// address on it, blue and underlined.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROWS = [
  "1 | Slipway | Site | Length",
  "2 | North | [Tide tables](https://tides.example/north?a=1&b=2) | 12",
  "3 | South | [the thwarts](#Oars!A2) | 9",
  "4 | East | [Write to us](mailto:slip@tides.example) | 7",
  "5 | West | none | 6",
];

const sheetFile = (file: string): string => join(`${file}.ao`, "sheets/Slipways.md");
const read = (file: string): string => readFileSync(sheetFile(file), "utf8");
const save = async (file: string): Promise<{ exit: number; text: string }> => runAo(["save", file], NO_RENDERER);

/** A workbook of slipways, its links typed in the cells, saved. */
async function slipways(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Slipways.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "book.md"), "1. Slipways\n2. Oars\n");
  writeFileSync(sheetFile(file), `${ROWS.join("\n")}\n`);
  writeFileSync(join(`${file}.ao`, "sheets/Oars.md"), "A1: Oar\nA2: Ash\n");
  const s = await save(file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

function edit(file: string, from: string, to: string): void {
  const text = read(file);
  expect(text).toContain(from);
  writeFileSync(sheetFile(file), text.replace(from, () => to));
}

/** Each cell with a link of the sheet, and where the file has it go: an address of the relationships, or a place. */
function links(file: string): Record<string, string> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const book = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof book === "string") throw new Error(book);
  const part = book.model.sheets.find((s) => s.name === "Slipways")?.part ?? "";
  const text = (name: string): string => {
    const x = partXml(opened.doc, name as PartName);
    return x?.ok === true ? x.xml.text : "";
  };
  const rels = text(part.replace(/([^/]+)$/u, "_rels/$1.rels"));
  const attr = (tag: string, name: string): string | undefined => new RegExp(` ${name}="([^"]*)"`, "u").exec(tag)?.[1];
  const targets = new Map([...rels.matchAll(/<Relationship [^>]*>/gu)].map(([r]) => [attr(r, "Id"), attr(r, "Target")]));
  const tags = [...text(part).matchAll(/<hyperlink [^>]*>/gu)].map(([t]) => t);
  return Object.fromEntries(tags.map((t) => [attr(t, "ref"), attr(t, "location") ?? targets.get(attr(t, "r:id")) ?? "nowhere"]));
}

/** A cell's text and its font's line and colour. */
function cell(file: string, row: number, col: number): readonly unknown[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets.find((s) => s.name === "Slipways")?.cells.get(row, col);
  const v = c?.cached;
  const font = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
  return [v?.kind === "text" ? v.s : v?.kind === "number" ? v.n : null, font?.underline != null, font?.color ?? null];
}

describe("a link typed in a cell", () => {
  it("goes in as the cell's words with the address on it, blue and underlined, and shows under its row", async () => {
    const file = await slipways();
    expect(links(file)).toEqual({
      B2: "https://tides.example/north?a=1&amp;b=2",
      B3: "Oars!A2",
      B4: "mailto:slip@tides.example",
    });
    expect(cell(file, 2, 2)).toEqual(["Tide tables", true, "0563C1"]);
    expect(read(file)).toContain("2 | North | Tide tables | 12\n  link on B2: https://tides.example/north?a=1&b=2\n");
    expect(read(file)).toContain("3 | South | the thwarts | 9\n  link on B3: #Oars!A2\n");
  });

  it("goes in with a new row, and a number typed so stays a number", async () => {
    const file = await slipways();
    edit(file, "5 | West | none | 6\n", "5 | West | none | 6\n+ | Mizzen | [Mizzen page](www.mizzen.example) | [4](tel:+15550100)\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(links(file)).toMatchObject({ B6: "https://www.mizzen.example", C6: "tel:+15550100" });
    expect(cell(file, 6, 2)).toEqual(["Mizzen page", true, "0563C1"]);
    expect(cell(file, 6, 3)[0]).toBe(4);
  });

  it("stays text behind a ', and two in one cell are refused, as a cell has one", async () => {
    const file = await slipways();
    appendFileSync(sheetFile(file), "A8: '[kept](https://kept.example)\nA9: [one](https://one.example) or [two](https://two.example)\n");
    const s = await save(file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/A9: .*: a cell of Excel has one link: put each in a cell of its own/u);
    expect(cell(file, 8, 1)).toEqual(["[kept](https://kept.example)", false, null]);
    expect(Object.keys(links(file))).toEqual(["B2", "B3", "B4"]);
  });
});

describe("a link's line", () => {
  it("gives a link another address, takes one off with its look, and puts one on a cell that has none", async () => {
    const file = await slipways();
    edit(file, "https://tides.example/north?a=1&b=2", "https://tides.example/new");
    edit(file, "  link on B4: mailto:slip@tides.example\n", "");
    edit(file, "5 | West | none | 6\n", "5 | West | none | 6\n  link on A5: #'Oars'!A1\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(links(file)).toEqual({ B2: "https://tides.example/new", B3: "Oars!A2", A5: "Oars!A1" });
    expect(cell(file, 4, 2)).toEqual(["Write to us", false, null]);
    expect(cell(file, 5, 1)).toEqual(["West", true, "0563C1"]);
    expect(s.text).toContain("link on B2 changed: https://tides.example/new");
    expect(s.text).toContain("link on B4 taken off");
  });

  it("is refused where it goes nowhere, with what to write, and gives its cell no look", async () => {
    const file = await slipways();
    edit(file, "5 | West | none | 6\n", "5 | West | none | 6\n  link on A5: #Rowlocks!A1\n  link on C5: the harbour page\n");
    const s = await save(file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/link on A5.*not written, since the workbook has no sheet Rowlocks.*Slipways, Oars/u);
    expect(s.text).toMatch(/link on C5.*not written, since the harbour page is no address.*https:\/\//u);
    expect(cell(file, 5, 1)).toEqual(["West", false, null]);
    expect(read(file)).toContain("  link on A5: #Rowlocks!A1\n");
  });

  it("keeps a colour of the cell's own", async () => {
    const file = await slipways();
    appendFileSync(join(`${file}.ao`, "format.md"), "\n## Slipways\nA5: color 7A1F1F\n");
    edit(file, "5 | West | none | 6\n", "5 | West | none | 6\n  link on A5: https://west.example\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(cell(file, 5, 1)).toEqual(["West", true, "7A1F1F"]);
  });

  it("goes with its row where rows are sorted or deleted", async () => {
    const file = await slipways();
    appendFileSync(sheetFile(file), "sort by Length, smallest first\n");
    expect((await save(file)).exit).toBe(0);
    expect(links(file)).toEqual({ B5: "https://tides.example/north?a=1&amp;b=2", B4: "Oars!A2", B3: "mailto:slip@tides.example" });
    edit(file, "4 | South | the thwarts | 9\n  link on B4: #Oars!A2\n", "");
    expect((await save(file)).exit).toBe(0);
    expect(Object.keys(links(file)).toSorted()).toEqual(["B3", "B4"]);
  });

  it("shows for the first 40 links of a sheet; the rest are counted, and a line with no address takes one off", async () => {
    const file = await slipways();
    const more = Array.from({ length: 45 }, (_, k) => `E${20 + k}: [page ${k}](https://p${k}.example)\n`);
    appendFileSync(sheetFile(file), more.join(""));
    expect((await save(file)).exit).toBe(0);
    expect(read(file).match(/^ {2}link on /gmu)).toHaveLength(40);
    expect(read(file)).toMatch(/^# 8 more cells have a link, from E57 to E64/mu);
    appendFileSync(sheetFile(file), "  link on E64:\n");
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(Object.keys(links(file))).toHaveLength(47);
    expect(links(file)).not.toHaveProperty("E64");
  });
});
