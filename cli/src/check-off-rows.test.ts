// ao check on a new table with a row whose figure is not what the others of the row make, as it is in the other rows: in a
// Word file, on a slide and on a new sheet; and what may well be so left alone.
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { box } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { table } from "./testing/clauses.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Rows = readonly (readonly (string | number)[])[];
const HEAD = ["Boat", "Hire", "Oars", "Bait", "To pay"];
const BOATS = ["Skiff", "Gig", "Barge", "Punt", "Canoe", "Wherry", "Dory", "Yawl", "Ketch", "Coble"];
/** What each boat pays, `off` more in the rows of these numbers. */
const dues = (off: Readonly<Record<number, number>> = {}): Rows => [
  HEAD,
  ...BOATS.map((boat, k) => {
    const [hire, oars, bait] = [120 + 7.25 * k, 14.1 + k, (k % 3) * 2.5];
    return [boat, hire, oars, bait, Number((hire + oars + bait + (off[k] ?? 0)).toFixed(2))];
  }),
];
const sheet = (rows: Rows, name = "Dues"): XSheet => {
  const s = new XSheet(name);
  rows.forEach((r, k) => s.line(k + 1, 1, r.map((v): XCell | null => (v === "" ? null : { v, ...(k === 0 ? { s: { font: { bold: true } } } : {}) }))));
  return s;
};
const book = (...sheets: readonly XSheet[]): string => bookFile("Dues.xlsx", [...sheets]);
async function told(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => /other rows, and not here|rows, and not in \d/u.test(l));
}

const ONE = '"To pay" is "Hire" to "Bait" together in the 9 other rows, and not here: 134.5, 16.1 and 5 makes 155.6, not 165.6. Put right the one that is wrong, or say in your reply what else is in it.';

it("names a row whose sum leaves the way of the others, in a workbook, a Word file and a deck", async () => {
  expect(await told(book(sheet(dues({ 2: 10 }))))).toEqual([`- sheet "Dues", E4: ${ONE}`]);
  const inWords = dues({ 2: 10 }).map((r) => r.map(String));
  expect(await told(wordFile("Dues.docx", para("What each boat pays.") + table(...inWords.map((r) => r.map((c) => para(c))))))).toEqual([`- a table's row ("Barge | 134.5 | 16.1 | 5 | 165.6"): ${ONE}`]);
  const deck = smallDeck("Dues", [{ layout: "Title Only", pieces: [titleOf("What each boat pays"), { kind: "table", name: "Dues", box: box(1, 2, 8, 4), rows: inWords }] }]);
  expect(await told(written("Dues.pptx", deck))).toEqual([`- slide 1 ("Barge | 134.5 | 16.1 | 5 | 165.6"): ${ONE}`]);
});

it("says of figures a last digit apart that they were rounded too late, and names an amount that is not its number times its price", async () => {
  expect(await told(book(sheet(dues({ 1: 0.01, 6: -0.01 }))))).toEqual([
    '- sheet "Dues", E3 and E8: "To pay" is "Hire" to "Bait" together in 8 rows, and not in 2 others, here the first: 127.25, 15.1 and 2.5 makes 144.85, not 144.86, as figures do that were added up before they were rounded. Add the figures up as they stand there, or say in your reply that some are a last digit apart.',
  ]);
  const loads = (off = 0): Rows => [["Boat", "Loads", "A load", "Came to"], ...BOATS.map((boat, k) => [boat, 3 + 2 * k, 14.5 + k, (3 + 2 * k) * (14.5 + k) + (k === 4 ? off : 0)])];
  expect(await told(book(sheet(loads(30))))).toEqual(['- sheet "Dues", D6: "Came to" is "Loads" times "A load" in the 9 other rows, and not here: 11 times 18.5 makes 203.5, not 233.5. Put right the one that is wrong, or say in your reply what else is in it.']);
  expect(await told(book(sheet(loads())))).toEqual([]);
});

it("says nothing where all rows keep it, too many do not, a note stands beside such a row alone, or the sheet was there", async () => {
  expect(await told(book(sheet(dues())))).toEqual([]);
  expect(await told(book(sheet(dues({ 0: 5, 3: 8, 6: 2 }))))).toEqual([]);
  const noted = dues({ 2: 10 }).map((r, k) => [...r, k === 0 ? "Note" : k === 3 ? "with the late fee" : ""]);
  expect(await told(book(sheet(noted)))).toEqual([]);
  expect(await told(book(sheet(dues({ 2: 10 }))), book(sheet(dues({ 2: 10 }))))).toEqual([]);
  expect(await told(book(sheet([["Boat", "Days"], ["Skiff", 4]], "Days"), sheet(dues({ 2: 10 }))), book(sheet([["Boat", "Days"], ["Skiff", 4]], "Days")))).toEqual([`- sheet "Dues", E4: ${ONE}`]);
});
