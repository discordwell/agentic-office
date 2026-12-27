// ao check names slips of the pen in new lines: what no line means to say, and the mark or capital letter that the line
// before it had.
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINES = [
  "The slip at Quay Lane opens on 4 May 2031 at 9.30 am and shuts at 5 pm (see the plan).",
  "Members pay £1,200 a year. Guests pay £35 a day, and 12% of that goes to the oar loft.",
  "Tove Berg keeps the keys. You can reach her on 01632 960 114 or at keys@heronrowers.example.",
  "The loft is dry, warm and light. We tarred it in the 3rd week of March.",
  "Boats that are left on the slip overnight are moved to the yard, which costs £20.",
  "“Leave no trace” is the rule on the water.",
];
const text = (lines: readonly string[]): string => wordFile("Slip.docx", lines.map((l) => para(l)).join(""));
const said = async (now: string, old?: string): Promise<string[]> => {
  const { text: out } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return out.split("\n").filter((l) => l.includes("a slip of the pen")).map((l) => l.replace(/^- |: the new words have a slip of the pen| Put it right\.$/gu, ""));
};
const changed = (k: number, line: string): Promise<string[]> => said(text(LINES.with(k, line)), text(LINES));

describe("ao check on a slip in a changed line", () => {
  it.each([
    ["a bracket that does not close", 0, "The slip at Quay Lane opens on 4 May 2031 at 9.30 am and shuts at 6 pm (see the plan.", `"and shuts at 6 pm (see the plan." (the ( is not closed)`],
    ["a bracket that does not close behind one that does", 0, "The slip (the long one) at Quay Lane opens on 4 May 2031 at 9.30 am and shuts at 6 pm (see the plan.", `"and shuts at 6 pm (see the plan." (the ( is not closed)`],
    ["a quotation that does not close", 5, "“Leave no trace is the rule on the water and in the loft.", `"“Leave no trace" (the “ is not closed)`],
    ["a space before a full stop", 3, "The loft is dry, warm and light . We tarred it in the 3rd week of April.", `"dry, warm and light . We tarred it" (a space before the mark)`],
    ["no full stop at the end", 3, "The loft is dry, warm and light. We tarred it in the 3rd week of April", `"the 3rd week of April" (it ends there, without its full stop)`],
    ["a line that breaks off", 4, "Boats that are left on the slip overnight are moved to the yard, which costs £25 and", `"which costs £25 and" (it ends there, without its full stop)`],
    ["a small letter at a sentence's start", 3, "The loft is dry, warm and light. we tarred it in the 3rd week of April.", `"warm and light. we tarred it in" ("We" as before)`],
    ["two sentences run together", 3, "The loft is dry, warm and light.We tarred it in the 3rd week of April.", `"is dry, warm and light.We tarred it in" (no space behind the full stop)`],
    ["a word in two", 4, "Boats that are left on the slip over- night are moved to the yard, which costs £25.", `"left on the slip over- night are moved to" (a word in two)`],
    ["an amount without its comma", 1, "Members pay £1300 a year. Guests pay £35 a day, and 12% of that goes to the oar loft.", `"Members pay £1300 a year. Guests" ("£1,200" had its comma)`],
    ["an amount with a digit too many", 1, "Members pay £1,3000 a year. Guests pay £35 a day, and 12% of that goes to the oar loft.", `"Members pay £1,3000 a year. Guests" (a digit too many behind the comma)`],
    ["two signs for a share", 1, "Members pay £1,200 a year. Guests pay £35 a day, and 15%% of that goes to the oar loft.", `"£35 a day, and 15%% of that goes" (a % too many)`],
    ["a phone number a digit short", 2, "Tove Berg keeps the keys. You can reach her on 01632 960 11 or at keys@heronrowers.example.", `"can reach her on 01632 960 11 or at keys@heronrowers.example." (10 digits, and 11 before)`],
    ["an address with a comma", 2, "Tove Berg keeps the keys. You can reach her on 01632 960 114 or at keys@heronrowers,example.", `"01632 960 114 or at keys@heronrowers,example." (a comma in the address)`],
    ["minutes past the hour", 0, "The slip at Quay Lane opens on 4 May 2031 at 9.75 am and shuts at 5 pm (see the plan).", `"on 4 May 2031 at 9.75 am and shuts at" (no such time)`],
    ["an hour past the day", 0, "The slip at Quay Lane opens on 4 May 2031 at 9.30 am and shuts at 25:00 (see the plan).", `"am and shuts at 25:00 (see the plan)." (no such time)`],
    ["a greeting with no name", 5, "Dear Ms ,", `"Dear Ms ," (the name is missing)`],
    ["two titles", 2, "Ms Mr Berg keeps the keys. You can reach her on 01632 960 114 or at keys@heronrowers.example.", `"Ms Mr Berg keeps the" (a title too many)`],
    ["an amount as a program prints it", 1, "Members pay £1,310.5 a year. Guests pay £35 a day, and 12% of that goes to the oar loft.", `"Members pay £1,310.5 a year. Guests" (one digit behind the point)`],
  ])("names %s", async (_, k, line, seen) => {
    expect(await changed(k, line)).toEqual([`the text: ${seen}.`]);
  });

  it.each([
    ["a plain change", 4, "Boats that are left on the slip overnight are moved to the yard, which costs £25."],
    ["an item that others follow now", 4, "Boats that are left on the slip overnight are moved to the yard, which costs £25; and"],
    ["things that a letter counts", 0, "The slip at Quay Lane opens on 4 May 2031 at a) 9.30 am and b) 2 pm, and shuts at 5 pm (see the plan)."],
    ["a line in another form", 3, "Dry, warm, light · tarred in the 3rd week of March"],
    ["an amount in millions", 1, "Members pay £1,200 a year. Guests bring £310.5 million a day, and 12% of that goes to the oar loft."],
    ["a full stop set off from an address", 4, "Boats that are left on the slip overnight are moved to the yard, see https://heronrowers.example/yard ."],
    ["an address at the end of a line", 3, "The loft is dry, warm and light. We tarred it in March, see https://heronrowers.example/loft"],
    ["a mark behind its name", 4, "Boats that are left on the slip overnight are written down with a comma , or a semicolon ; between them."],
    ["a new phone number", 2, "Tove Berg keeps the keys. You can reach her on 01632 960 118 or at keys@heronrowers.example."],
  ])("says nothing of %s", async (_, k, line) => {
    expect(await changed(k, line)).toEqual([]);
  });

  it("says nothing of a slip that stood there before, or of a quotation over two lines", async () => {
    const slip = LINES.with(3, "The loft is dry, warm and light . We tarred it in the 3rd week of April.");
    expect(await said(text(slip.with(4, "Boats that are left overnight are moved .")), text(slip))).toEqual([]);
    expect(await said(text([...LINES.slice(0, 5), "“Leave no trace is the rule on the water.", "It holds in the loft too.”"]), text(LINES))).toEqual([]);
  });
});

it("says nothing of a bracket that lines of a program open and close further down, and names one that none closes", async () => {
  const deck = (lines: readonly string[]): string => written("Slip.pptx", smallDeck("Slip", [{ layout: "Title and Content", pieces: [titleOf("The loft"), contentOf(lines)] }]));
  const was = ["add_dues(loft = heron, order = by(day), mode = last)", "count_boats(loft = heron, slip = quay)"];
  const program = ["add_dues(loft = heron, order = by(day),", "rate = first(day),", "mode = last)"];
  expect(await said(deck([...program, "count_boats(loft = heron, slip = quay, day = 4"]), deck(was))).toEqual([`the slides: "count_boats(loft = heron," (the ( is not closed).`]);
});

it("says nothing of a line that begins small now as those of its list do, and names it where they do not", async () => {
  const list = (first: string, next: string): string => text([...LINES, `${first} – the boat that two may row, which is kept in the loft all the winter.`, `${next} – the boat for four, which is kept on the slip.`]);
  expect(await said(list("skiff", "gig"), list("Skiff", "gig"))).toEqual([]);
  expect(await said(list("skiff", "Gig"), list("Skiff", "Gig"))).toEqual([`the text: "skiff – the boat that" ("Skiff" as before).`]);
});

it("takes the stop of a word cut short for no sentence's end", async () => {
  const [was, now] = ["Each entry has a note. The number of boats is one of them, and the length another.", "Each entry has a note, e.g. the number of boats or i.e. the length of the longest one. The rest is left out."];
  expect(await said(text(LINES.with(3, now)), text(LINES.with(3, was)))).toEqual([]);
});

it("names them in a new file, on a slide and in a cell", async () => {
  expect(await said(text(["Members pay £1,3000 a year, and guests pay 15%% more."]))).toEqual([`the text: "Members pay £1,3000 a year, and" (a digit too many behind the comma) and "and guests pay 15%% more." (a % too many).`]);
  const deck = (l: string): string => written("Slip.pptx", smallDeck("Slip", [{ layout: "Title and Content", pieces: [titleOf("The loft"), contentOf([l])] }]));
  expect(await said(deck("The loft opens at 9.75 am."), deck("The loft opens at 9.30 am."))).toEqual([`the slides: "The loft opens at 9.75 am." (no such time).`]);
  const book = (l: string): string => {
    const s = new XSheet("Hires");
    s.line(1, 1, [{ v: "Boat" }, { v: "Note" }]);
    s.line(2, 1, [{ v: "Skiff" }, { v: l }]);
    return bookFile("Slip.xlsx", [s]);
  };
  expect(await said(book("Is lent out until 17 pm on weekdays"), book("Is lent out until 5 pm on weekdays"))).toEqual([`the workbook: "lent out until 17 pm on weekdays" (no such time).`]);
});

it("leaves a cell that ends in the points of a list, which have no stop at their end", async () => {
  const book = (note: string): string => {
    const s = new XSheet("Lofts");
    s.line(1, 1, [{ v: "Note" }]);
    s.line(2, 1, [{ v: note }]);
    return bookFile("Lofts.xlsx", [s]);
  };
  const note = (last: string): string => `The loft is dry and warm. We tar it in the spring of each year.\n• 16 of 28 oars are varnished\n• ${last}`;
  expect(await said(book(note("The rudders are still at the yard - no day yet")), book(note("The rudders are at the yard.")))).toEqual([]);
});
