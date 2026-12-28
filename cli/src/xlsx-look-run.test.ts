// A look typed in format.md with no ` · ` between its words is read as if one stood there, which the save says once; a
// word among them that is none of a look is left out and named, and the rest written. A number format's code, a cell a
// look is like, a table's name and a face keep the words they hold, and `border bold` is a border and bold.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook of coble parts saved, then again with these lines in format.md. */
async function looked(...lines: readonly string[]) {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Cobles.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | Coble | Weight\n2 | Thwart | 46113\n3 | Keelson | 2\n");
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  appendFileSync(join(`${file}.ao`, "format.md"), `\n## Sheet1\n${lines.join("\n")}\n`);
  return { file, ...(await runAo(["save", file], NO_RENDERER)) };
}
function modelIn(file: string) {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model;
}
/** What the file holds of B2's look. */
function lookOf(file: string): Record<string, unknown> {
  const m = modelIn(file);
  const c = m.sheets[0]?.cells.get(2, 2);
  const look = c === undefined ? undefined : m.styles.classOf(c.xf);
  if (look === undefined) throw new Error("B2 has no look");
  const { font, align, fill, numberFormat } = look;
  return { bold: font.bold, italic: font.italic, size: font.size, face: font.name, color: font.color, fill, across: align.horizontal, number: numberFormat.code };
}

const RUNS: readonly (readonly [string, Record<string, unknown>, string])[] = [
  ["bold size 14", { bold: true, size: 14 }, "bold · size 14"],
  ["bold, size 14", { bold: true, size: 14 }, "bold · size 14"],
  ["Bold italic fill DDEBF7 align center", { bold: true, italic: true, fill: "DDEBF7", across: "center" }, "Bold · italic · fill DDEBF7 · align center"],
  ["size 14 and bold with fill yellow", { size: 14, bold: true, fill: "FFFF00" }, "size 14 · bold · fill yellow"],
  ["font Georgia bold size 12", { face: "Georgia", bold: true, size: 12 }, "font Georgia · bold · size 12"],
  ["bold number #,##0.00", { bold: true, number: "#,##0.00" }, "bold · number #,##0.00"],
  ["number d mmm yyyy bold", { bold: true, number: "d mmm yyyy" }, "number d mmm yyyy · bold"],
];

describe("look words typed with no dots between them", () => {
  it.each(RUNS)("`%s` gives each of its looks, and the save says how it read them", async (typed, holds, read) => {
    const { file, exit, text } = await looked(`B2: ${typed}`);
    expect(exit, text).toBe(0);
    expect(lookOf(file)).toMatchObject(holds);
    expect(text).toContain(`\`${typed}\` is read as \`${read}\``);
  });

  it.each([
    ["top border medium 1F4E79 bold", "bold · top border medium 1F4E79"],
    ["border bold", "bold · border"],
    ["bold thick bottom border", "bold · bottom border thick"],
  ])("`%s` draws its border and gives its look", async (typed, line) => {
    const { file, exit, text } = await looked(`B2: ${typed}`);
    expect(exit, text).toBe(0);
    expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toMatch(new RegExp(`^B2: ${line}$`, "mu"));
  });

  it("are said once, whatever the number of lines", async () => {
    const { text, exit } = await looked("A1: bold size 14", "B1: bold size 12", "A2: italic size 9");
    expect(exit, text).toBe(0);
    expect(text.match(/is read as/gu)).toHaveLength(1);
    expect(text).toMatch(/line \d+: `bold size 14` is read as `bold · size 14`, and so are lines \d+, \d+: a look's words are parted by ` · `/u);
  });

  it("are written but for a word of none, which is named, and the line stays to be mended", async () => {
    const { file, exit, text } = await looked("B2: bold sparkly size 14");
    expect(exit).toBe(1);
    expect(lookOf(file)).toMatchObject({ bold: true, size: 14 });
    expect(text).toContain('"sparkly" is no word of a look');
    expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toContain("sparkly");
  });
});

describe("words that are of one thing", () => {
  it.each([
    ['number 0.0 "bold size"', { bold: false, number: '0.0 "bold size"' }],
    ["number # ##0", { number: "# ##0" }],
    ["font Rockwell Extra Bold", { face: "Rockwell Extra Bold", bold: false }],
    ["fill light green", { fill: "92D050" }],
  ])("are not cut apart: %s", async (typed, holds) => {
    const { file, exit, text } = await looked(`B2: ${typed}`);
    expect(exit, text).toBe(0);
    expect(lookOf(file)).toMatchObject(holds);
    expect(text).not.toContain("is read as");
  });

  it("a table keeps its name, and takes a look beside it", async () => {
    const named = await looked("A1:B3: table Bold");
    expect(named.exit, named.text).toBe(0);
    expect(modelIn(named.file).sheets[0]?.tables.map((t) => t.name)).toEqual(["Bold"]);
    const looks = await looked("A1:B3: table Gearing bold");
    expect(looks.exit, looks.text).toBe(0);
    expect(modelIn(looks.file).sheets[0]?.tables.map((t) => t.name)).toEqual(["Gearing"]);
    expect(lookOf(looks.file)).toMatchObject({ bold: true });
  });

  it("a look like a cell's keeps the cell, and takes another beside it", async () => {
    const { file } = await looked("A2: bold · fill DDEBF7");
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, readFileSync(format, "utf8").replace(/^A2: .*$/mu, "$&\nB2: like A2 size 14"));
    const { exit, text } = await runAo(["save", file], NO_RENDERER);
    expect(exit, text).toBe(0);
    expect(lookOf(file)).toMatchObject({ bold: true, fill: "DDEBF7", size: 14 });
  });

  it("words that take a look back are refused whole, never given", async () => {
    const { file, exit, text } = await looked("B2: take bold off size 14");
    expect(exit).toBe(1);
    expect(text).toContain('"take bold off size 14" is no word of a look');
    expect(lookOf(file)).toMatchObject({ bold: false });
  });
});
