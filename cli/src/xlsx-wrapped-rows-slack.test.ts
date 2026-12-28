// A row ao makes tall enough for wrapped words is a little taller than their lines need. Excel and LibreOffice break
// and space lines each in its own way, so a row that just fits in the one is cut at its last line in the other: a row
// gets one line more for every five. A line is as tall as the sheet's own row where the words are in the workbook's
// font, and is counted in the cell's own face, a wide one filling a line sooner. Rows nobody touched keep their height.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LINE = 15;

/** `n` words of ten letters: in a column 14 wide each takes a line of its own. */
const words = (n: number): string => Array.from({ length: n }, () => "clinkering").join(" ");

type Row = { readonly text: string; readonly attrs?: string; readonly font?: string };

/** Sheet "Strakes": a plank and its wrapped remark a row, B 14 wide, a row of no height of its own `usual` points tall. */
function strakes(rows: readonly Row[], usual = LINE, merges: readonly string[] = []): string {
  const s = new XSheet("Strakes");
  s.cols.push({ min: 1, max: 1, width: 12 }, { min: 2, max: 2, width: 14 });
  s.line(1, 1, [{ v: "Plank" }, { v: "Remark" }]);
  rows.forEach(({ text, font }, k) =>
    s.line(k + 2, 1, [
      { v: `Plank ${k + 1}` },
      { v: text, s: { wrap: true, ...(font === undefined ? {} : { font: { name: font } }) } },
    ]),
  );
  for (const m of merges) s.merges.push(m);
  let book = writeXlsx({ title: "Strakes", sheets: [s], names: [], date1904: false });
  book = withPart(book, "xl/worksheets/sheet1.xml", 'defaultRowHeight="15"', `defaultRowHeight="${usual}"`);
  rows.forEach(({ attrs = "" }, k) => {
    book = withPart(book, "xl/worksheets/sheet1.xml", `<row r="${k + 2}"`, `<row r="${k + 2}"${attrs}`);
  });
  return written("Strakes.xlsx", book);
}

/** The heights of the rows after the first, and the receipt's lines on them, once the remark of each row in `now` is written. */
async function reworded(
  file: string,
  now: Readonly<Record<string, string>>,
): Promise<{ heights: (number | null)[]; said: string[] }> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Strakes.md");
  let text = readFileSync(sheet, "utf8");
  for (const [row, to] of Object.entries(now)) {
    const line = new RegExp(`^(B${row}: |${row} \\| Plank \\d \\| ).*$`, "mu");
    expect(text).toMatch(line);
    text = text.replace(line, `$1${to}`);
  }
  writeFileSync(sheet, text);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const rows = (s?.cells.rowNumbers() ?? []).filter((r) => r > 1);
  return {
    heights: rows.map((r) => s?.rows.get(r)?.size ?? null),
    said: saved.text.split("\n").filter((l) => l.includes("pt tall")),
  };
}

it("gives a row it sizes one line more for every five of its words, and leaves the rows nobody touched", async () => {
  const file = strakes([{ text: "Sound." }, { text: "Sound." }, { text: words(6), attrs: ' ht="90" customHeight="1"' }]);
  const { heights, said } = await reworded(file, { 2: words(10), 3: words(3) });
  expect(heights).toEqual([12 * LINE, 3 * LINE, 90]);
  expect(said).toHaveLength(2);
});

it("makes a row whose height the file fixed taller for the words a save made longer, and says so", async () => {
  const file = strakes([{ text: words(2), attrs: ' ht="30" customHeight="1"' }]);
  const { heights, said } = await reworded(file, { 2: words(5) });
  expect(heights).toEqual([6 * LINE]);
  expect(said).toEqual([expect.stringMatching(/^- Strakes row 2 made 90 pt tall/u)]);
});

it("makes the last row of a merge over several rows taller where the words need more than they have", async () => {
  const file = strakes([{ text: "Sound." }, { text: "" }], LINE, ["B2:B3"]);
  const { heights, said } = await reworded(file, { 2: words(5) });
  expect((heights[0] ?? LINE) + (heights[1] ?? LINE)).toBe(6 * LINE);
  expect(said).toHaveLength(1);
});

it("counts a line as tall as the sheet's own rows, which Excel measured for its font", async () => {
  const file = strakes([{ text: "Sound." }], 17);
  expect((await reworded(file, { 2: words(5) })).heights).toEqual([6 * 17]);
});

it("counts the lines in the cell's own face: two words that share a line in Calibri do not in Verdana", async () => {
  const pairs = Array.from({ length: 10 }, () => "mizzen").join(" ");
  const file = strakes([{ text: "Sound." }, { text: "Sound.", font: "Verdana" }]);
  expect((await reworded(file, { 2: pairs, 3: pairs })).heights).toEqual([6 * LINE, 12 * LINE]);
});
