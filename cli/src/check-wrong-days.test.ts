// ao check on a day that is not its date's, in a Word file, a deck, a workbook and a PDF: a day of the week, and one
// that the calendar sets for the year, in a sentence and in a row under a heading for dates.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pagesOf } from "./testing/pdf-pages.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const MEND = "Look up which of the two is meant, and set the other by it.";
const HELD = "The barn is let on Friday 6 May 2027.";
const NEW = "The supper is on Friday 5 May 2027, and the hall opens at six.";
const SAID = `"Friday 5 May 2027", but 5 May 2027 is a Wednesday. ${MEND}`;

async function lines(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.includes(MEND));
}

it("names a day of the week that its date does not fall on in each kind of file, but not one that stood there", async () => {
  const word = (...texts: string[]): string => wordFile("Supper.docx", texts.map((t) => para(t)).join(""));
  expect(await lines(word(HELD, NEW), word(HELD))).toEqual([`- the text: ${SAID}`]);
  const deck = (...texts: string[]): string => written("Supper.pptx", smallDeck("Supper", [{ layout: "Title Only", pieces: [titleOf("Harvest supper"), ...texts.map((t, k) => boxOf(`Line ${k}`, 2 + k, t, { size: 14 }))] }]));
  expect(await lines(deck(HELD, NEW), deck(HELD))).toEqual([`- slide 1 "Harvest supper": ${SAID}`]);
  const book = (...texts: string[]): string => {
    const s = new XSheet("Plan");
    s.cols.push({ min: 1, max: 1, width: 80 });
    texts.forEach((v, k) => s.line(k + 1, 1, [{ v }]));
    return bookFile("Supper.xlsx", [s]);
  };
  expect(await lines(book(HELD, NEW), book(HELD))).toEqual([`- sheet "Plan": ${SAID}`]);
  const pdf = (...texts: string[]): string => written("Supper.pdf", pagesOf(texts));
  expect(await lines(pdf(HELD, NEW), pdf(HELD))).toEqual([`- page 2: ${SAID}`]);
});

it("names a day that the calendar sets beside another date in a sentence, and not one that the date only follows", async () => {
  const word = (text: string): string => wordFile("Supper.docx", para("The supper is after Easter.") + para(text));
  const of = (text: string): Promise<string[]> => lines(word(text), word("To come."));
  expect(await of("The barn is shut on Easter Sunday, 29 March 2027.")).toEqual([`- the text: "Easter Sunday" stands beside 29 March 2027, and in 2027 it is 28 March. ${MEND}`]);
  expect(await of("The barn is shut on 27 March 2027 (good Friday).")).toHaveLength(1);
  for (const right of [
    "The barn is shut on good Friday, 26 March 2027.",
    "The barn is shut from Easter Sunday until 5 April 2027.",
    "The barn is shut on 25 December 2026, Boxing day 26 December 2026 and later.",
    "Boxing day, 28 December 2026, is the substitute day.",
    "The Orthodox church has Easter Sunday, 2 May 2027.",
  ])
    expect(await of(right)).toEqual([]);
});

it("names such a day in a row beside the date that its column is headed for", async () => {
  /** From Friday 26 March 2027 on. */
  const day = (k: number): XCell => ({ v: 46472 + k, s: { numFmt: "dd/mm/yyyy" } });
  const calls = (head: readonly string[], rows: readonly (readonly XCell[])[]): string => {
    const s = new XSheet("Days");
    s.cols.push({ min: 1, max: 4, width: 16 });
    s.line(1, 1, head.map((v) => ({ v })));
    rows.forEach((r, k) => s.line(k + 2, 1, r));
    return bookFile("Calls.xlsx", [s]);
  };
  const HEAD = ["Date", "Weekday", "Calls", "Note"];
  const none = calls(HEAD, [[day(0), { v: "Fri" }, { v: 0 }]]);
  const wrong = (first: number): string =>
    calls(HEAD, [
      [day(0), { v: "Fri" }, { v: first }],
      [day(1), { v: "Sat" }, { v: 165 }, { v: "Easter Sunday" }],
      [day(3), { v: "Sun" }, { v: 0 }, { v: "Easter monday" }],
    ]);
  expect(await lines(wrong(0), none)).toEqual([`- sheet "Days": "Easter Sunday" (D3) stands beside 27/03/2027, and in 2027 it is 28 March; "Sun" (B4) stands beside 29/03/2027, a Monday. ${MEND}`]);
  expect(await lines(wrong(4), wrong(0))).toEqual([]);
  // The last day to order by, and the service that runs on a day, are not that day.
  expect(await lines(calls(["Order by", "Holiday"], [[day(-3), { v: "Easter Sunday" }]]), none)).toEqual([]);
  expect(await lines(calls(["Date", "Service"], [[day(3), { v: "Sunday" }]]), none)).toEqual([]);
});

it("says nothing of a list whose rows have another day than their date, as the calls for a boat do, and names a row of one where they agree", async () => {
  const list = (...rows: readonly (readonly [day: number, wants: string])[]): string => {
    const s = new XSheet("Calls");
    s.line(1, 1, ["Date", "Name", "Day"].map((v) => ({ v })));
    // Monday 3 May 2027 and the days after it.
    rows.forEach(([d, wants], k) => s.line(k + 2, 1, [{ v: 46510 + d, s: { numFmt: "dd/mm/yyyy" } }, { v: `Caller ${k + 1}` }, { v: wants }]));
    return bookFile("Calls.xlsx", [s]);
  };
  const apart = [[0, "Sat"], [1, "Sun"], [2, "Wed"]] as const;
  expect(await lines(list(...apart, [3, "Sun"]), list(...apart))).toEqual([]);
  const alike = [[0, "Mon"], [1, "Tue"], [2, "Sat"]] as const;
  expect(await lines(list(...alike, [3, "Sun"]), list(...alike))).toEqual([`- sheet "Calls": "Sun" (C5) stands beside 06/05/2027, a Thursday. ${MEND}`]);
});

it("names such a day in every row of a list whose dates show their month in letters", async () => {
  const tides = (gig: number): string => {
    const s = new XSheet("Tides");
    s.cols.push({ min: 1, max: 3, width: 16 });
    s.line(1, 1, ["Day", "Date", "Boat"].map((v) => ({ v })));
    // Tuesdays: 2 March, 6 April and 4 May 2027.
    [["Skiff", 46448], ["Gig", gig], ["Barge", 46511]].forEach(([boat, n], k) => s.line(k + 2, 1, [{ v: "Tuesday" }, { v: n, s: { numFmt: "d mmm yyyy" } }, { v: boat }] as XCell[]));
    return bookFile("Tides.xlsx", [s]);
  };
  expect(await lines(tides(46484), tides(46483))).toEqual([`- sheet "Tides": "Tuesday" (A3) stands beside 7 Apr 2027, a Wednesday. ${MEND}`]);
});

it("names a day that its month does not have, and none that a number of things before a month only looks like", async () => {
  const word = (text: string): string => wordFile("Supper.docx", para("The barn is let by the week.") + para(text));
  const of = async (text: string, was = "To come."): Promise<string[]> => (await runAo(["check", word(text), "--against", word(was)], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  const NAME = "Write the day that is meant, or, if it was given so, leave it and name this in your reply.";
  expect(await of("The barn is let until 31 June 2027.")).toEqual([`- the text: it says "31 June 2027", and June has 30 days. ${NAME}`]);
  expect(await of("The rent is due by the 31st of April.")).toEqual([`- the text: it says "31st of April", and April has 30 days. ${NAME}`]);
  expect(await of("The rent is due on February 29, 2027.")).toEqual([`- the text: it says "February 29, 2027", and February 2027 has 28 days. ${NAME}`]);
  for (const right of ["The rent is due on 29 February 2028.", "The rent is due by 29 February.", "There were 31 June lets and 35 April ones.", "In June 31 people came.", "The barn is let until 31 May 2027."]) expect(await of(right)).toEqual([]);
  expect(await of("The barn is let until 31 June 2027, and the hall too.", "The barn is let until 31 June 2027.")).toEqual([]);
});
