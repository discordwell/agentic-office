// What somebody changed by hand in the charts of a deck, a Word file and a workbook between two versions, and what of
// that a third has not.
import { afterEach, expect, it } from "vitest";
import { box, type GChart } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { handChanges, handLost } from "./check/by-hand.ts";
import { limitOf } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { chartWord } from "./testing/word-chart.ts";

afterEach(removeCopies);

const env = process.env;
const changed = (a: string, b: string): Promise<string[] | null> => handChanges(a, b, env, limitOf(env));
const lost = async (a: string, b: string, c: string): Promise<string[] | undefined> => (await handLost(a, b, c, env, limitOf(env)))?.map((f) => `${f.at}: ${f.seen}`);
const GONE = "the person changed this after your last turn, and the file has it no more";

const MONTHS = ["March", "April", "May"];
const HILL = { name: "Hill", values: [14, 22, 31] };
const MARSH = { name: "Marsh", values: [9, 12, 24] };
const HONEY: GChart = { title: "Honey by yard", categories: MONTHS, series: [HILL, MARSH] };
const deck = (chart: GChart, title = "The spring harvest"): string =>
  written("Honey.pptx", smallDeck("Honey", [{ layout: "Title Only", pieces: [titleOf(title), { kind: "chart", name: "Chart 2", box: box(1, 2, 8, 4), chart: 0 }] }], [], [chart]));
const withLast = (value: number): GChart => ({ ...HONEY, series: [HILL, { name: "Marsh", values: [9, 12, value] }] });

it("names the value typed over behind a deck's chart, and that the next version has the old one again", async () => {
  const [was, now] = [deck(HONEY), deck(withLast(28))];
  expect(await changed(was, now)).toEqual(['the chart "Honey by yard" on slide 1: row "May", Marsh: 24 is now 28']);
  expect(await lost(was, now, deck(HONEY, "The spring harvest, in kilos"))).toEqual([`the chart "Honey by yard" on slide 1: ${GONE}: row "May", Marsh: 28 is 24 again`]);
  expect(await lost(was, now, deck(withLast(28), "The spring harvest, in kilos"))).toEqual([]);
});

it("names a series and a category put in or taken out, and a new name of one", async () => {
  const chart = 'the chart "Honey by yard" on slide 1: ';
  const was = deck(HONEY);
  expect(await changed(was, deck({ ...HONEY, series: [HILL, MARSH, { name: "Orchard", values: [3, 5, 8] }] }))).toEqual([`${chart}"series: Orchard" is new`]);
  expect(await changed(was, deck({ ...HONEY, series: [MARSH] }))).toEqual([`${chart}"series: Hill" is gone`]);
  expect(await changed(was, deck({ ...HONEY, series: [HILL, { ...MARSH, name: "Fen" }] }))).toEqual([`${chart}"series: Marsh" is now "series: Fen"`]);
  const june = deck({ ...HONEY, categories: [...MONTHS, "June"], series: [{ name: "Hill", values: [14, 22, 31, 35] }, { name: "Marsh", values: [9, 12, 24, 27] }] });
  expect(await changed(was, june)).toEqual([`${chart}the row "June | 35 | 27" is new`]);
  expect(await changed(june, was)).toEqual([`${chart}the row "June | 35 | 27" is gone`]);
  // PowerPoint draws the name of an only series as the title; LibreOffice writes it out.
  expect(await changed(deck({ ...HONEY, title: "", series: [HILL] }), deck({ ...HONEY, title: "Hill", series: [HILL] }))).toEqual([]);
});

it("names a value of a Word file's chart, and none that was only stored in other digits", async () => {
  const days = (last: number): string => chartWord("Days.docx", [["Edda", 12], ["Odo", last]], [["Edda", 12], ["Odo", last]]);
  expect(await changed(days(7), days(9))).toEqual(['the chart: row "Odo", Days: 7 is now 9']);
  expect(await changed(days(0.1 + 0.2), days(0.3))).toEqual([]);
});

it("names the cells a workbook's chart draws where they are others, and a value once, in its cell", async () => {
  const book = (last: number, to: number, over = 0): string => {
    const s = new XSheet("Yards");
    if (over > 0) s.line(1, 1, [{ v: "Honey in kilos" }]);
    s.line(1 + over, 1, [{ v: "Month" }, { v: "Hill" }]);
    [...MONTHS, "June"].forEach((m, i) => s.line(2 + i + over, 1, [{ v: m }, { v: [14, 22, 31, last][i] ?? 0 }]));
    const at = (col: string, first: number, end: number): string => `Yards!$${col}$${first + over}:$${col}$${end + over}`;
    const series = [{ name: `Yards!$B$${1 + over}`, cat: at("A", 2, to), val: at("B", 2, to) }];
    s.chart = { title: "Honey", from: [4, 1], to: [11, 16], series, cache: [{ cat: MONTHS, val: [14, 22, 31] }] };
    return bookFile("Honey.xlsx", [s]);
  };
  expect(await changed(book(35, 5), book(38, 5))).toEqual(['sheet "Yards": B5 ("June", Hill): 35 is now 38']);
  expect(await changed(book(35, 4), book(35, 5))).toEqual(['the chart "Honey" on sheet "Yards": "series: Hill, Yards!B2:B4, by Yards!A2:A4" is now "series: Hill, Yards!B2:B5, by Yards!A2:A5"']);
  // The chart went down with its rows: nobody changed what it draws.
  expect(await changed(book(35, 5), book(35, 5, 1))).toEqual(['sheet "Yards": the row "Honey in kilos" is new in row 1']);
});
