// What a column's printed words become in a workbook: a figure its number and a date its day, each shown as printed, and
// everything else its words. One that reads two ways stays as words with the reason, unless another cell settles it.
import { expect, test } from "vitest";
import { renderNumber } from "../../core/sml/numfmt.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { habitsOf, readColumn, type CellValue, type Habits } from "./column.ts";
import { cutInTwo } from "./look.ts";
import { standOf, wordsStand } from "./stand.ts";

const NONE: Habits = { point: null, dayFirst: null };
const read = (texts: readonly string[], beyond: Habits = NONE, commas = false, right = true): CellValue[] => readColumn(texts.map((text) => ({ text, right })), beyond, commas);
/** Each cell's number, beside what a workbook shows for it where that is not what was printed; words alone for words. */
const held = (texts: readonly string[], cells = read(texts)): unknown[] =>
  cells.map(({ value: v }, i) => {
    if (v.k === "words") return v.text;
    const r = renderNumber({ kind: "number", n: v.n }, v.format, false);
    return "shown" in r && r.shown === texts[i] ? v.n : [v.n, r];
  });

test("figures become numbers that show as they were printed", () => {
  for (const [texts, numbers] of [
    [["1,234.50", "980.00", "(12.00)"], [1234.5, 980, -12]],
    [["\u00a31,200", "\u00a386", "-\u00a34"], [1200, 86, -4]],
    [["12 %", "9.5%", "+3%"], [0.12, 0.095, 0.03]],
    [["12 kg", "7 kg"], [12, 7]],
  ] as const)
    expect(held(texts)).toEqual(numbers);
});

test("codes, ranges, figures too long for a number, and clauses set left stay words", () => {
  for (const texts of [["00412", "20031"], ["1234567890123456", "7,000,000,000,000,000"], ["2 to 4", "about 60"], ["12 kg", "3 boxes", "4 l"]]) expect(held(texts)).toEqual(texts);
  const clauses = ["1.9", "1.10", "2.0"];
  expect([held(clauses, read(clauses, NONE, false, false)), held(clauses)]).toEqual([clauses, [1.9, 1.1, 2]]);
});

test("dates become days that show as they were printed, and a day no calendar has stays words", () => {
  for (const [texts, days] of [
    [["3 Sep 2026", "14 Sep 2026"], [46268, 46279]],
    [["June 1, 2026"], [46174]],
    [["2026-06-01"], [46174]],
    [["Mon 1 Jun 2026"], [46174]],
    [["03/04/2026", "14/04/2026"], [46115, 46126]],
    [["03/04/2026", "04/14/2026"], [46085, 46126]],
    [["31 Jun 2026", "Tue 1 Jun 2026"], ["31 Jun 2026", "Tue 1 Jun 2026"]],
  ] as const)
    expect(held(texts)).toEqual(days);
});

test("a figure or a date that reads two ways is read as the file's others are, and stays words with a doubt where none says", () => {
  const sure = [read(["1.234"], habitsOf(["1.234,50", "7,25"]), true), read(["03/04/2026"], habitsOf(["25/12/2025"]))];
  expect(sure.map(([c]) => (c === undefined || c.value.k === "words" ? c : c.value.n))).toEqual([1234, 46115]);
  for (const [cell] of [read(["1.234"], NONE, true), read(["03/04/2026"])]) expect([cell?.value.k, cell?.doubt]).toEqual(["words", expect.any(String)]);
});

test("two lines of a cell are one figure or date where the cell was too narrow for it", () => {
  expect([cutInTwo("104.", "6"), cutInTwo("(1,", "250)"), cutInTwo("03/04/", "2026")]).toEqual([true, true, true]);
  expect([cutInTwo("104", "6"), cutInTwo("Bed 4", "7"), cutInTwo("north", "gate")]).toEqual([false, false, false]);
});

test("a column stands left, centred or right by where its words start and end, and its labels keep their steps", () => {
  const from = (x0: number, wide: number): Span => ({ x0, x1: x0 + wide });
  const about = (mid: number, wide: number): Span => ({ x0: mid - wide / 2, x1: mid + wide / 2 });
  const labels = [from(72, 60), from(80, 90), from(80, 70), from(88, 40), from(88, 55), from(80, 64), from(72, 81)];
  const stand = standOf(labels, [from(72, 30)], false);
  expect([stand.align, labels.map((l) => wordsStand(l, stand).steps)]).toEqual(["left", [0, 1, 1, 2, 2, 1, 0]]);
  expect(standOf([40, 62, 18, 30].map((w) => about(150, w)), [about(150, 50)], false).align).toBe("centre");
  expect(standOf([40, 62, 18, 30].map((w) => from(200 - w, w)), [from(170, 30)], true).align).toBe("right");
  // All cells of one width: the heading says.
  const codes = [from(100, 24), from(100, 24), from(100, 24)];
  expect([from(100, 50), from(74, 50)].map((h) => standOf(codes, [h], false).align)).toEqual(["left", "right"]);
});
