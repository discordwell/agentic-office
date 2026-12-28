// A column of wrapped text that a save makes narrower takes more lines, so each row whose text no longer shows whole is
// made as tall as it: Excel draws a row as tall as the file stores it, and the text was cut off without a word. A
// height set by hand that showed the text whole grows too, as no line of the folder sets one; a height by hand that
// cut the text before is someone's choice and stays, as do rows whose text still fits, rows with no height stored, which
// the program that opens the file sizes, and every row where the column is made wider.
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
const [SHORT, LONG] = [
  "Key by the side door.",
  "The north gate sticks after rain, so allow time to free it before the first boat of the day is due to come in, as it must.",
];

/** Sheet "Gates": a gate and its wrapped remark a row, B 110 wide; each row stored with its attributes `rows`. */
function gates(rows: readonly { readonly text: string; readonly attrs: string }[]): string {
  const s = new XSheet("Gates");
  s.cols.push({ min: 1, max: 1, width: 12 }, { min: 2, max: 2, width: 110 });
  s.line(1, 1, [{ v: "Gate" }, { v: "Remark" }]);
  rows.forEach(({ text }, k) => s.line(k + 2, 1, [{ v: `Gate ${k + 1}` }, { v: text, s: { wrap: true } }]));
  const book = writeXlsx({ title: "Gates", sheets: [s], names: [], date1904: false });
  const stored = rows.reduce(
    (b, { attrs }, k) => withPart(b, "xl/worksheets/sheet1.xml", `<row r="${k + 2}"`, `<row r="${k + 2}"${attrs}`),
    book,
  );
  return written("Gates.xlsx", stored);
}

/** Each remark's row height, null for none stored, and the receipt, after a save that gives column B `width`. */
async function widened(file: string, width: number): Promise<{ heights: (number | null)[]; said: string[] }> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const text = readFileSync(format, "utf8");
  expect(text).toContain("B 110");
  writeFileSync(format, text.replace("B 110", `B ${width}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  const rows = (sheet?.cells.rowNumbers() ?? []).filter((r) => r > 1);
  return {
    heights: rows.map((r) => sheet?.rows.get(r)?.size ?? null),
    said: saved.text.split("\n").filter((l) => l.includes("pt tall")),
  };
}

const ONE_LINE = ' ht="15"';
const BY_HAND = ' ht="15" customHeight="1"';

it("makes the rows of a wrapped column it narrows as tall as their text, and says so", async () => {
  const file = gates([LONG, SHORT, LONG].map((text) => ({ text, attrs: ONE_LINE })));
  expect(await widened(file, 40)).toEqual({
    heights: [45, 15, 45],
    said: ["- Gates rows 2, 4 made 45 pt tall, so their wrapped text shows whole"],
  });
});

it("makes a height set by hand taller only where it showed the text whole", async () => {
  const file = gates([
    { text: LONG, attrs: BY_HAND },
    { text: `${LONG} ${LONG}`, attrs: BY_HAND },
    { text: `${LONG} ${LONG}`, attrs: ONE_LINE },
  ]);
  expect((await widened(file, 40)).heights).toEqual([45, 15, 105]);
});

it("leaves a row with no height stored for the program that opens the file to size", async () => {
  expect(await widened(gates([{ text: LONG, attrs: "" }]), 40)).toEqual({ heights: [null], said: [] });
});

it("leaves every height where the column is made wider", async () => {
  const file = gates([{ text: `${LONG} ${LONG}`, attrs: ONE_LINE }]);
  expect(await widened(file, 120)).toEqual({ heights: [15], said: [] });
});
