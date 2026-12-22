// What a column's printed words become in a workbook: a figure its number and a date its day, each shown as printed,
// and everything else its words. A figure or a date that reads two ways stays as words with the reason, unless
// another cell of its column, its table or its file settles it.
import { describe, expect, it } from "vitest";
import { renderNumber } from "../../core/sml/numfmt.ts";
import { habitsOf, readColumn, type CellValue, type Habits } from "./column.ts";
import { cutInTwo } from "./look.ts";

const NONE: Habits = { point: null, dayFirst: null };
const read = (texts: readonly string[], beyond: Habits = NONE, commas = false, right = true): CellValue[] =>
  readColumn(texts.map((text) => ({ text, right })), beyond, commas);
/** Each cell's value and what a workbook shows for it; words alone for words. */
const held = (cells: readonly CellValue[]): (readonly [number, string] | string)[] =>
  cells.map(({ value: v }) => {
    if (v.k === "words") return v.text;
    const r = renderNumber({ kind: "number", n: v.n }, v.format, false);
    return [v.n, "shown" in r ? r.shown : "?"] as const;
  });

describe("a column's figures", () => {
  it.each([
    [["1,234.50", "980.00", "(12.00)"], [[1234.5, "1,234.50"], [980, "980.00"], [-12, "(12.00)"]]],
    [["£1,200", "£86", "-£4"], [[1200, "£1,200"], [86, "£86"], [-4, "-£4"]]],
    [["12 %", "9.5%", "+3%"], [[0.12, "12 %"], [0.095, "9.5%"], [0.03, "+3%"]]],
    [["\u22124.2", "\u20132.5", "0.8"], [[-4.2, "-4.2"], [-2.5, "-2.5"], [0.8, "0.8"]]],
    [["12 kg", "7 kg"], [[12, "12 kg"], [7, "7 kg"]]],
    [["0", "1,185"], [[0, "0"], [1185, "1,185"]]],
  ])("%j are numbers that show as printed", (texts, values) => {
    expect(held(read(texts))).toEqual(values);
    expect(read(texts).map((c) => c.doubt)).toEqual(texts.map(() => null));
  });

  it.each([
    ["00412", "20031"],
    ["1234567890123456", "7,000,000,000,000,000"],
    ["2 to 4", "about 60"],
    ["n/a", "\u2013"],
    ["12 kg", "3 boxes", "4 l"],
  ])("%j, %j are words", (...texts) => {
    expect(held(read(texts))).toEqual(texts);
  });

  it("that are clauses or versions are words, set left, and fractions set right are numbers", () => {
    expect(held(read(["1.9", "1.10", "2.0"], NONE, false, false))).toEqual(["1.9", "1.10", "2.0"]);
    expect(held(read(["1.9", "1.10", "2.0"]))).toEqual([[1.9, "1.9"], [1.1, "1.10"], [2, "2.0"]]);
  });

  it("with a point in thousands are read by the file's other figures, and stay as words with the reason where none says", () => {
    const by = habitsOf(["1.234,50", "7,25"]);
    expect(by.point).toBe(",");
    expect(read(["1.234", "12.500"], by, true).map((c) => (c.value.k === "number" ? c.value.n : null))).toEqual([1234, 12500]);
    const [cell] = read(["1.234"], NONE, true);
    expect(cell?.value).toEqual({ k: "words", text: "1.234" });
    expect(cell?.doubt).toContain('"1.234" may be over a thousand or a fraction');
  });
});

describe("a column's dates", () => {
  it.each([
    [["3 Sep 2026", "14 Sep 2026"], [[46268, "3 Sep 2026"], [46279, "14 Sep 2026"]]],
    [["1 June 2026", "3 May 2026"], [[46174, "1 June 2026"], [46145, "3 May 2026"]]],
    [["June 1, 2026"], [[46174, "June 1, 2026"]]],
    [["2026-06-01"], [[46174, "2026-06-01"]]],
    [["01.06.2026"], [[46174, "01.06.2026"]]],
    [["Mon 1 Jun 2026"], [[46174, "Mon 1 Jun 2026"]]],
    [["03/04/2026", "14/04/2026"], [[46115, "03/04/2026"], [46126, "14/04/2026"]]],
    [["03/04/2026", "04/14/2026"], [[46085, "03/04/2026"], [46126, "04/14/2026"]]],
  ])("%j are days that show as printed", (texts, values) => {
    expect(held(read(texts))).toEqual(values);
  });

  it("in figures whose order no other date shows stay as words, and are read where the file shows it", () => {
    const [cell] = read(["03/04/2026"]);
    expect(cell?.value).toEqual({ k: "words", text: "03/04/2026" });
    expect(cell?.doubt).toContain("is day 3 of month 4 or day 4 of month 3");
    expect(held(read(["03/04/2026"], habitsOf(["25/12/2025"])))).toEqual([[46115, "03/04/2026"]]);
  });

  it("no calendar has, or whose day of the week is another, stay as words with the reason", () => {
    const cells = read(["31 Jun 2026", "Tue 1 Jun 2026"]);
    expect(held(cells)).toEqual(["31 Jun 2026", "Tue 1 Jun 2026"]);
    expect(cells.map((c) => c.doubt)).toEqual([expect.stringContaining("no calendar has"), expect.stringContaining("another day of the week")]);
  });
});

describe("two lines of a cell", () => {
  it("are one figure or date where the cell was too narrow for it, and two words where each is one", () => {
    expect([cutInTwo("104.", "6"), cutInTwo("(1,", "250)"), cutInTwo("03/04/", "2026")]).toEqual([true, true, true]);
    expect([cutInTwo("104", "6"), cutInTwo("Bed 4", "7"), cutInTwo("north", "gate")]).toEqual([false, false, false]);
  });
});
