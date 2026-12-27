// ao check on what a text says of a table, a chart or a list as a whole, once their figures changed and it did not: a
// total that no row gives, one that is twice another or more than it, a change in percent, an amount over its points.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const KEEP = "Make the two agree, or, if these words are meant to stay, name it in your reply.";
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.endsWith(KEEP)).map((l) => l.replace(/^- .*?\(".*?"\): /u, "").replace(` ${KEEP}`, ""));
}
type Rows = readonly (readonly string[])[];
const table = (rows: Rows): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => `<w:gridCol w:w="2000"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const word = (line: string, rows: Rows): string => wordFile("Quay.docx", para("What the quay took in.") + para(line) + table(rows));
/** What the boats carried and paid; those of the Barge as given. */
const boats = (loads: string, dues: string): Rows => [["Boat", "Loads", "Dues"], ["Skiff", "40", "£1,240"], ["Gig", "30", "£980"], ["Barge", loads, dues]];
const [WAS, IS] = [boats("20", "£610"), boats("35", "£1,310")];

it.each<[line: string, words: string]>([
  ["The boats carried 90 loads.", `"90" was what the rows under "Loads" came to, and they come to 105 now.`],
  ["The boats paid £2,830 this year.", `"£2,830" was what the rows under "Dues" came to, and they come to £3,530 now.`],
  ["The Skiff carried twice as many loads as the Barge.", `"twice" was said of "Skiff" and "Barge", 40 and 20, which are 40 and 35 now.`],
  ["The Gig had more loads than the Barge.", `"more" was said of "Gig" and "Barge", 30 and 20, which are 30 and 35 now.`],
])("names what a sentence says of the table as it was: %s", async (line, words) => {
  expect(await said(word(line, IS), word(line, WAS))).toEqual([words]);
});

it.each([
  "The boats were to carry 90 loads by the plan.",
  "The quay has room for 90 people.",
  "The Skiff and the Barge are twice as old as the quay.",
  "The boats carried 105 loads, and not the 90 of May.",
  "The Skiff is let to three or more people, as the Barge is.",
])("says nothing of a plan, of something else, or of what fits: %s", async (line) => {
  expect(await said(word(line, IS), word(line, WAS))).toEqual([]);
});

it("names a total in a note under a list of a workbook, and none where the note went along", async () => {
  const book = (note: string, rows: Rows): string => {
    const s = new XSheet("Quay");
    s.cols.push({ min: 1, max: 3, width: 18 });
    rows.forEach((r, k) => s.line(k + 1, 1, r.map((c, i) => ({ v: k > 0 && i > 0 ? Number(c.replace(/[£,]/gu, "")) : c }))));
    s.line(7, 1, [{ v: note }]);
    return bookFile("Quay.xlsx", [s]);
  };
  const note = "The boats paid £2,830 this year.";
  expect(await said(book(note, IS), book(note, WAS))).toEqual([`"£2,830" was what the rows under "Dues" came to, and they come to £3,530 now.`]);
  expect(await said(book("The boats paid £3,530 this year.", IS), book(note, WAS))).toEqual([]);
});

it("names an amount over points that made it", async () => {
  const list = (lead: string, tar: string): string =>
    wordFile("Quay.docx", para("What the quay buys.") + para(lead) + [`Tar for the slip: ${tar}`, "A new gate: £4,000", "Oars: £3,000"].map((t) => para(t, "ListBullet")).join(""));
  const lead = "The £12,000 goes to three things:";
  expect(await said(list(lead, "£6,500"), list(lead, "£5,000"))).toEqual([`"£12,000" was what the 3 points under it came to, and they come to £13,500 now.`]);
  expect(await said(list("The £14,000 goes to three things:", "£5,000"), list(lead, "£5,000"))).toEqual([`"£14,000" was "£12,000", and the points under it come to £12,000.`]);
  expect(await said(list("The £13,500 goes to three things:", "£6,500"), list(lead, "£5,000"))).toEqual([]);
});

/** A slide of a title and what stands under it, with a chart of the loads that three boats carried. */
const slide = (title: string, under: readonly GPiece[], values: readonly number[] = [40, 30, 20], series = "Loads"): string =>
  written(
    "Quay.pptx",
    smallDeck(
      "Quay",
      [{ layout: "Title Only", pieces: [titleOf(title), ...under, { kind: "chart", name: "Boats", box: box(1, 3, 7, 4), chart: 0, alt: "What the boats carried" }] }],
      [],
      [{ title: "", categories: ["Skiffs", "Gigs", "Barges"], series: [{ name: series, values: [...values] }] }],
    ),
  );

it.each<[title: string, words: string]>([
  ["90 loads carried, 40 of them by Skiffs", `"90" was what the values of "Loads" came to, and they come to 105 now.`],
  ["The Skiffs carry twice as much as the Barges", `"twice" was said of "Skiffs" and "Barges", 40 and 20, which are 40 and 35 now.`],
])("names what a slide's title says of its chart as it was: %s", async (title, words) => {
  expect(await said(slide(title, [], [40, 30, 35]), slide(title, []))).toEqual([words]);
});

it("names a change in percent that the line beside it no longer makes", async () => {
  const line = (to: string): GPiece => boxOf("Says", 1.6, `Dues went from £10,000 in 2026 to ${to} in 2027.`, { size: 18 });
  expect(await said(slide("Dues are up 12%", [line("£11,900")]), slide("Dues are up 12%", [line("£11,200")]))).toEqual([`"12%" was the change from £10,000 to £11,200, and from £10,000 to £11,900 it is 19%.`]);
  expect(await said(slide("Dues are up 19%", [line("£11,900")]), slide("Dues are up 12%", [line("£11,200")]))).toEqual([]);
});

it("names shares that a chart drew of a whole and draws no more", async () => {
  const lines = async (now: string, old: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.includes("came to 100%"));
  const was = slide("Who carries what", [], [0.4, 0.35, 0.25], "Share");
  expect(await lines(slide("Who carries what", [], [0.45, 0.35, 0.25], "Share"), was)).toEqual([expect.stringContaining("the shares that the chart draws came to 100% and come to 105% now")]);
  expect(await lines(slide("Who carries what", [], [0.45, 0.3, 0.25], "Share"), was)).toEqual([]);
});

it("names the figure of a card whose words name a row of the slide's table", async () => {
  const cards = (gig: string, fig: string, under = "paid by the Gig"): string =>
    written(
      "Quay.pptx",
      smallDeck("Quay", [
        {
          layout: "Title Only",
          pieces: [
            titleOf("What the boats paid"),
            { kind: "table", name: "Dues", box: box(1, 2, 6, 2), rows: [["Boat", "Dues"], ["Skiff", "£1,240"], ["Gig", gig], ["Barge", "£2,310"]] },
            { ...boxOf("Figure", 4.4, fig, { size: 32 }), box: box(8, 2, 3, 0.8) },
            { ...boxOf("Words", 5.2, under, { size: 16 }), box: box(8, 2.9, 3, 0.5) },
          ],
        },
      ]),
    );
  expect(await said(cards("£1,120", "£980"), cards("£980", "£980"))).toEqual([`"£980" was the figure of "Gig" in a table, under "Dues", which says "£1,120" now.`]);
  expect(await said(cards("£1,120", "£1,120"), cards("£980", "£980"))).toEqual([]);
  expect(await said(cards("£1,120", "£980", "spent on tar"), cards("£980", "£980", "spent on tar"))).toEqual([]);
});

it("names a title that counts the points under it, and none that counts something else", async () => {
  const counted = async (title: string, now: readonly string[]): Promise<string[]> => {
    const of = (points: readonly string[]): string => written("Quay.pptx", smallDeck("Quay", [{ layout: "Title and Content", pieces: [titleOf(title), contentOf([...points])] }]));
    const { text } = await runAo(["check", of(now), "--against", of(["Tar the slip", "Mend the gate", "Paint the loft"])], { PATH: "" });
    return text.split("\n").filter((l) => l.includes("it counts"));
  };
  const four = ["Tar the slip", "Mend the gate", "Paint the loft", "Order the oars"];
  expect(await counted("Three things to do by May", four)).toEqual([`- slide 1 ("Three things to do by May"): it counts 3, and there are 4 since this work. Make it agree, unless it counts something else.`]);
  expect(await counted("Three boats and what they need", four)).toEqual([]);
});

it("takes the number of a house in a list for no total", async () => {
  const book = (barge: number, note: string): string => {
    const s = new XSheet("Quay");
    s.line(1, 1, ["Boat", "Kept at", "Loads"].map((v) => ({ v })));
    [["Skiff", "12 Oar Street", 87], ["Gig", note, 70], ["Barge", "9 Oar Street", barge]].forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
    return bookFile("Quay.xlsx", [s]);
  };
  expect(await said(book(35, "177 Quay Lane"), book(20, "177 Quay Lane"))).toEqual([]);
  expect(await said(book(35, "Of 177 loads"), book(20, "Of 177 loads"))).toEqual([expect.stringContaining("they come to 192 now")]);
});

it("does not add a new row that is a part of the one above it to what a sentence tells of the rows", async () => {
  const line = "The boats carried 90 loads.";
  const withNight = (words: string): Rows => [...WAS.slice(0, 2), [words, "15", "£200"], ...WAS.slice(2)];
  expect(await said(word(line, withNight("of which at night")), word(line, WAS))).toEqual([]);
  expect(await said(word(line, withNight("Punt")), word(line, WAS))).toEqual([`"90" was what the rows under "Loads" came to, and they come to 105 now.`]);
});

it("says nothing of a total in a sentence that the table's total row still gives, or over a table cut to some of its rows", async () => {
  const [line, all] = ["The boats paid £2,830 this year.", ["All boats, in total", "90", "£2,830"]];
  const asides: Rows = [...WAS, ["Lockers, if any are let", "", "£310"], all];
  expect(await said(word(line, asides), word(line, [...WAS, all]))).toEqual([]);
  const more: Rows = [...WAS, ["Punt", "12", "£205"], ["Raft", "10", "£145"]];
  expect(await said(word("The boats paid £3,180 this year.", more.slice(0, 4)), word("The boats paid £3,180 this year.", more))).toEqual([]);
  expect(await said(word("The boats paid £3,180 this year.", [...more.slice(0, 4), ["Raft", "10", "£155"]]), word("The boats paid £3,180 this year.", more))).toHaveLength(1);
  // One row that was taken out leaves the sentence behind.
  expect(await said(word("The boats paid £3,180 this year.", more.slice(0, 5)), word("The boats paid £3,180 this year.", more))).toEqual([`"£3,180" was what the rows under "Dues" came to, and they come to £3,035 now.`]);
});
