// A rule over a total: `top border` and `bottom border` draw that side's line alone, `border` every side's, each in the
// weight and the colour its words give (ECMA-376 Part 1, 18.8.4 border and 18.18.3 ST_BorderStyle), and format.md shows
// the line as it is in the file. Each result is read from the saved file.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const AUTO = '<color indexed="64"/>';

function partText(file: string, part: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, part);
  return read?.ok === true ? read.xml.text : "";
}

/** The sides of cell `at`'s border that have a line, as the file writes them. */
function sidesOf(file: string, at: string): string[] {
  const sheet = partText(file, "/xl/worksheets/sheet1.xml");
  const styles = partText(file, "/xl/styles.xml");
  const s = Number(new RegExp(`<c r="${at}"(?: [^>]*)? s="(\\d+)"`, "u").exec(sheet)?.[1] ?? "0");
  const xfs = /<cellXfs[^>]*>(.*?)<\/cellXfs>/su.exec(styles)?.[1] ?? "";
  const xf = xfs.match(/<xf [^>]*?(?:\/>|>.*?<\/xf>)/gsu)?.[s] ?? "";
  const borders = /<borders[^>]*>(.*?)<\/borders>/su.exec(styles)?.[1] ?? "";
  const border = borders.match(/<border(?: [^>]*)?>.*?<\/border>/gsu)?.[Number(/borderId="(\d+)"/u.exec(xf)?.[1] ?? "0")];
  return border?.match(/<(left|right|top|bottom) style="[^"]*">.*?<\/\1>/gsu) ?? [];
}

const formatOf = (file: string): string => readFileSync(join(`${file}.ao`, "format.md"), "utf8");
const lineOf = (file: string, range: string): string | undefined =>
  formatOf(file).split("\n").find((l) => l.startsWith(`${range}: `));

/** A new workbook of a cellar's stock and its total in row 5, saved with these look lines. */
async function cellar(looks: string): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Cellar.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "sheets/Sheet1.md"),
    "A1: Shelf\nB1: Jars\nA2: Plum\nB2: 14\nA3: Quince\nB3: 9\nA4: Damson\nB4: 21\nA5: Total\nB5: =SUM(B2:B4)\n",
  );
  return { file, text: await saved(file, looks) };
}

async function saved(file: string, looks: string): Promise<string> {
  writeFileSync(join(`${file}.ao`, "format.md"), `${formatOf(file).trimEnd()}\n${looks}\n`);
  const said = await runAo(["save", file], NO_RENDERER);
  return said.text;
}

it("draws a thin line over a total row and no other side's, and shows it as written", async () => {
  const { file, text } = await cellar("A5:B5: bold · top border");
  expect(text).not.toContain("Not written");
  expect(sidesOf(file, "A5")).toEqual([`<top style="thin">${AUTO}</top>`]);
  expect(sidesOf(file, "B5")).toEqual([`<top style="thin">${AUTO}</top>`]);
  expect(sidesOf(file, "B4")).toEqual([]);
  expect(lineOf(file, "A5:B5")).toBe("A5:B5: bold · top border");
});

it.each([
  ["A5:B5: top border medium 1F4E78", ['<top style="medium"><color rgb="FF1F4E78"/></top>'], "A5:B5: top border medium 1F4E78"],
  ["A5:B5: thick bottom border", [`<bottom style="thick">${AUTO}</bottom>`], "A5:B5: bottom border thick"],
  [
    "A5:B5: top border · bottom border double",
    [`<top style="thin">${AUTO}</top>`, `<bottom style="double">${AUTO}</bottom>`],
    "A5:B5: top border · bottom border double",
  ],
  [
    "A5:B5: border medium c00000",
    ["left", "right", "top", "bottom"].map((s) => `<${s} style="medium"><color rgb="FFC00000"/></${s}>`),
    "A5:B5: border medium C00000",
  ],
])("draws the sides, weight and colour a line names: %s", async (look, sides, shown) => {
  const { file, text } = await cellar(look);
  expect(text).not.toContain("Not written");
  expect(sidesOf(file, "A5")).toEqual(sides);
  expect(lineOf(file, "A5:B5")).toBe(shown);
});

it("puts a side's line on a boxed cell and leaves its other sides, and takes off what a line says no more", async () => {
  const { file } = await cellar("A1:B5: border");
  await saved(file, "A5:B5: top border thick");
  expect(sidesOf(file, "A5")).toEqual([
    ...["left", "right"].map((s) => `<${s} style="thin">${AUTO}</${s}>`),
    `<top style="thick">${AUTO}</top>`,
    `<bottom style="thin">${AUTO}</bottom>`,
  ]);

  const { file: other } = await cellar("A5:B5: border");
  const format = join(`${other}.ao`, "format.md");
  writeFileSync(format, formatOf(other).replace(/^A5:B5: border$/mu, "A5:B5: bottom border"));
  await runAo(["save", other], NO_RENDERER);
  expect(sidesOf(other, "A5")).toEqual([`<bottom style="thin">${AUTO}</bottom>`]);
  writeFileSync(format, formatOf(other).replace(/^A5:B5: bottom border$/mu, ""));
  await runAo(["save", other], NO_RENDERER);
  expect(sidesOf(other, "A5")).toEqual([]);
});

it("says that each row of a range has its line", async () => {
  const { file, text } = await cellar("A2:B4: bottom border D9D9D9");
  expect(sidesOf(file, "B3")).toEqual(['<bottom style="thin"><color rgb="FFD9D9D9"/></bottom>']);
  expect(text).toMatch(/A2:B4.*bottom border D9D9D9, a line under each of its 3 rows|bottom border D9D9D9, a line under each of its 3 rows/u);
});

it("says the form of a border no save draws, and writes the line's other words", async () => {
  const { file, text } = await cellar("A5:B5: bold · left border wavy");
  expect(text).toMatch(/Not written, to fix:\n- format\.md line \d+.*"left border wavy" is no border a save draws: a border is `border`, `top border` or `bottom border`.*`top border medium RRGGBB`/u);
  expect(formatOf(file)).toContain("A5:B5: bold");
});
