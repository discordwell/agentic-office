// ao check on what a sort leaves on its row numbers where a script writes the values of the rows anew and not their looks:
// the number formats, and a fill that marks a record out. And on new rows that a script wrote far under their list.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /changed places|new and like/u.test(l));
}

type Measure = readonly [name: string, value: number];
const POUNDS = "£#,##0";
const SHARE = "0.0%";
const MEASURES: readonly Measure[] = [["Sales", 41200], ["Margin", 0.342], ["Orders", 1830], ["Costs", 27100], ["Growth", 0.081]];
const FORMATS = [POUNDS, SHARE, "#,##0", POUNDS, SHARE];
function figures(rows: readonly Measure[], formats: readonly string[]): string {
  const s = new XSheet("Key figures");
  s.line(1, 1, [{ v: "Measure" }, { v: "This year" }]);
  rows.forEach(([name, value], k) => s.line(k + 2, 1, [{ v: name }, { v: value, s: { numFmt: formats[k] ?? "General" } }]));
  return bookFile("Figures.xlsx", [s], []);
}
const byName = <T extends readonly [string, ...unknown[]]>(rows: readonly T[]): T[] => rows.toSorted((a, b) => (a[0] < b[0] ? -1 : 1));

it("names figures that show in the format of the row that stood there before a sort", async () => {
  const old = (): string => figures(MEASURES, FORMATS);
  const sorted = byName(MEASURES);
  expect(await said(figures(sorted, FORMATS), old())).toEqual([
    '- sheet "Key figures", B4 to B6: rows changed places and their number formats did not: "Margin" shows "0", and showed "34.2%". Give each figure the format it had in its old row (openpyxl: number_format goes with the cell, not with the value).',
  ]);
  expect(await said(figures(sorted, sorted.map((m) => FORMATS[MEASURES.indexOf(m)] ?? "")), old())).toEqual([]);
});

it("says nothing of a sort that gave a column with several formats one", async () => {
  const shares: readonly Measure[] = [["Skiffs", 0.31], ["Gigs", 0.34], ["Punts", 0.08], ["Barges", 0.27]];
  const mixed = ["0%", SHARE, "0.00%", SHARE];
  expect(await said(figures(byName(shares), [SHARE, SHARE, SHARE, SHARE]), figures(shares, mixed))).toEqual([]);
  expect(await said(figures(byName(shares), mixed), figures(shares, mixed))).toHaveLength(1);
});

it.each([
  [["Growth"], 'it showed "8.1%" and shows "0.081" now, as its number format is gone. Give it the number format it had.'],
  [["Margin", "Growth"], 'B3 showed "34.2%" and shows "0.342" now, and so does 1 more cell that lost its number format. Give them the number format they had.'],
  [["Sales", "Margin", "Growth"], 'B2 showed "£41,200" and shows "41200" now, and so do 2 more cells that lost their number format. Give them the number format they had.'],
])("names figures that lost their number format: %s", async (names, words) => {
  const { text } = await runAo(["check", figures(MEASURES, FORMATS.map((f, k) => (names.includes(MEASURES[k]?.[0] ?? "") ? "General" : f))), "--against", figures(MEASURES, FORMATS)], { PATH: "" });
  expect(text.split("\n").filter((l) => /number format/u.test(l))).toEqual([expect.stringContaining(`: ${words}`)]);
});

type Item = readonly [name: string, place: string, count: number];
const ITEMS: readonly Item[] = [["Rope", "Yard", 12], ["Paint", "Shop", 30], ["Cleats", "Yard", 8], ["Fenders", "Shop", 5], ["Shackles", "Yard", 40], ["Tarps", "Shop", 9], ["Buoys", "Yard", 14]];
/** The list with a fill on the rows of `marked`; `under` are lines below it, each on its row. */
function stock(items: readonly Item[], marked: readonly number[] = [], under: readonly (readonly [row: number, line: Item | string])[] = [], setUp = 0): string {
  const s = new XSheet("Stock");
  s.line(1, 1, [{ v: "Item" }, { v: "Place" }, { v: "Count" }]);
  const lined: XStyle = { border: "thin" };
  const look = (row: number): XStyle => (marked.includes(row) ? { fill: "FFFF00" } : setUp > 0 ? lined : {});
  items.forEach((item, k) => s.line(k + 2, 1, item.map((v) => ({ v, s: look(k + 2) }))));
  for (let k = 0; k < setUp; k++) s.line(items.length + 2 + k, 1, [{ s: lined }, { s: lined }, { s: lined }]);
  for (const [row, line] of under) s.line(row, 1, typeof line === "string" ? [{ v: line }] : line.map((v) => ({ v })));
  return bookFile("Stock.xlsx", [s], []);
}

it("names a fill that marked a record out and is on another since a sort", async () => {
  const sorted = byName(ITEMS);
  expect(await said(stock(sorted, [4]), stock(ITEMS, [4]))).toEqual([
    '- sheet "Stock", row 4: rows changed places and the fill did not: it was on "Cleats" and is on "Fenders" now, while "Cleats" stands in row 3 without it. Take the look of each row along to its new place (openpyxl: a cell\'s _style stays where the value is written over).',
  ]);
  expect(await said(stock(sorted, [3]), stock(ITEMS, [4]))).toEqual([]);
});

it("leaves alone the fill of a list's first rows, stripes, and the one on its largest figure", async () => {
  const byCount = ITEMS.toSorted((a, b) => b[2] - a[2]);
  expect(await said(stock(byCount, [2]), stock(ITEMS, [2]))).toEqual([]);
  expect(await said(stock(byName(ITEMS), [2, 5, 8]), stock(ITEMS, [2, 5, 8]))).toEqual([]);
  const largest = [["Anchors", "Yard", 60], ...ITEMS.slice(0, 2), ["Zinc", "Shop", 99], ...ITEMS.slice(2)] as const;
  const other = [["Zinc", "Shop", 1], ...ITEMS.slice(2, 4), ["Anchors", "Yard", 60], ...ITEMS.slice(4), ...ITEMS.slice(0, 2)] as const;
  expect(await said(stock(other, [5]), stock(largest, [5]))).toEqual([]);
});

const ANCHORS: Item = ["Anchors", "Yard", 3];
it("names a new row that stands far under its list, below empty rows set up for more and below a note", async () => {
  expect(await said(stock(ITEMS, [], [[29, ANCHORS]], 20), stock(ITEMS, [], [], 20))).toEqual([
    '- sheet "Stock", row 29: new and like the rows of the list that ends in row 8, with 20 empty rows between them. Put it right under the list, from row 9 on.',
  ]);
  const NOTE = "Counted by the yard on the first of each month";
  expect(await said(stock(ITEMS, [], [[10, NOTE], [11, ANCHORS]]), stock(ITEMS, [], [[10, NOTE]]))).toEqual([
    `- sheet "Stock", row 11: new and like the rows of the list that ends in row 8, with "${NOTE.slice(0, 48)}" between them. Put it right under the list, from row 9 on.`,
  ]);
});

it("says nothing of rows under a heading of their own, or in a sheet whose lists stand one under the other", async () => {
  expect(await said(stock(ITEMS, [], [[12, "Lent out"], [13, ANCHORS]]), stock(ITEMS))).toEqual([]);
  const LENT: Item[] = [["Oars", "Shop", 4], ["Pumps", "Yard", 2], ["Lamps", "Shop", 7]];
  const second = LENT.map((l, k) => [k + 12, l] as const);
  expect(await said(stock(ITEMS, [], [[11, ["Lent", "Place", 0]], ...second, [17, ANCHORS]]), stock(ITEMS, [], [[11, ["Lent", "Place", 0]], ...second]))).toEqual([]);
});
