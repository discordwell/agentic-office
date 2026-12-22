// A row of numbers that count up, 1 to 6 over the pots of a dyepan, the weeks of a plan or years each worked out from
// the one before, is the header row of the rows of labels right under it, its corner empty or a word; and a row of a
// list whose figures happen to count up is one of its rows.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Value = string | number | XCell;
const BOLD: XStyle = { font: { bold: true } };
const DYES = ["Tansy", "Madder", "Weld", "Woad", "Lichen", "Walnut"];
const SKEINS = ["Merino", "Cheviot", "Gotland", "Ryeland"];

/** The blocks a sheet of `lines` from row 1 is laid out in, each as its range and its header row. */
async function blocks(lines: readonly (readonly Value[])[]): Promise<string[]> {
  const s = new XSheet("Dyes");
  lines.forEach((line, k) => s.line(k + 1, 1, line.map((v) => (v === "" ? null : typeof v === "object" ? v : { v }))));
  const file = bookFile("Dyes.xlsx", [s]);
  expect((await runAo(["open", file], { PATH: "" })).exit).toBe(0);
  const text = readFileSync(join(`${file}.ao`, "sheets", "Dyes.md"), "utf8");
  return [...text.matchAll(/^## (\S+): a row a line.* · header row (\d+)$/gmu)].map((m) => `${m[1]} under row ${m[2]}`);
}

/** A dyepan: its title, the pots' numbers beside `corner`, and rows A to D of what stands in each pot. */
const dyepan = (n: number, corner: string): Value[][] => [
  [`Dyepan ${n}`],
  [corner, 1, 2, 3, 4, 5, 6],
  ...["A", "B", "C", "D"].map((row, k) => [row, ...DYES.map((dye) => `${dye} ${n + k}`)]),
];
const weeks = SKEINS.map((skein, k) => [skein, ...DYES.map((_, w) => 40 * (k + 1) + 7 * w)]);

describe("a row of numbers that count up over rows of labels", () => {
  it("heads each of three dyepans one under another, its corner empty", async () => {
    expect(await blocks([...dyepan(1, ""), [""], [""], ...dyepan(2, ""), [""], [""], ...dyepan(3, "")])).toEqual([
      "A2:G6 under row 2",
      "A10:G14 under row 10",
      "A18:G22 under row 18",
    ]);
  });

  it("does so with one empty row between the dyepans, and with a word in its corner", async () => {
    expect(await blocks([...dyepan(1, "Row"), [""], ...dyepan(2, "Row"), [""], ...dyepan(3, "Row")])).toEqual([
      "A2:G6 under row 2",
      "A9:G13 under row 9",
      "A16:G20 under row 16",
    ]);
  });

  it.each(["", "Skein"])("heads the figures of six weeks, its corner %j", async (corner) => {
    expect(await blocks([["Grams dyed by week"], [""], [corner, 1, 2, 3, 4, 5, 6], ...weeks])).toEqual([
      "A3:G7 under row 3",
    ]);
  });

  it("is the header row the rows are read under where words stand over it", async () => {
    expect(await blocks([["Skein", "Week"], ["", 1, 2, 3, 4, 5, 6], ...weeks])).toEqual(["A2:G6 under row 2"]);
  });

  it("heads years each worked out from the one before", async () => {
    const years: Value[] = [
      { v: "Skein", s: BOLD },
      { v: 2031, s: BOLD },
      { v: 2032, f: "B3+1", s: BOLD },
      { v: 2033, f: "C3+1", s: BOLD },
    ];
    expect(await blocks([["Grams dyed by year"], [""], years, ...weeks.map((w) => w.slice(0, 4))])).toEqual([
      "A3:D7 under row 3",
    ]);
  });
});

it("a row of a list whose three figures happen to count up is one of its rows, past an empty row too", async () => {
  const row = (skein: string, ...figures: number[]): Value[] => [skein, "washed", ...figures, 9];
  const list = [
    ["Skein", "State", "Alum", "Iron", "Tin", "Hours"],
    row("Merino", 4, 2, 6),
    row("Cheviot", 3, 3, 1),
    row("Gotland", 5, 1, 2),
    [""],
    row("Ryeland", 1, 2, 3),
    row("Shetland", 6, 2, 4),
    row("Romney", 2, 5, 3),
  ];
  expect(await blocks(list)).toEqual(["A1:F8 under row 1"]);
});
