// ao check on small words and endings that no longer fit the word beside them since a replacement or a new number: "a
// owner", "a £80 fee", "the 3nd meeting", "1 boats".
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { drawnPdf, inAny, widthInAny, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("do not fit each other"));
}
/** The rules of a quay with one line of their own. */
const rules = (line: string): string => wordFile("Quay.docx", `${para("What those who row from the quay should know of it.")}${para(line)}${para("Tea is on the slipway.")}`);
const line = (at: string, words: string): string => `- ${at}: the new words do not fit each other: ${words}. Make the small word or the ending fit the word beside it.`;

it.each<[was: string, now: string, words: string]>([
  ["Then a grower may let a bed to the club.", "Then a owner may let a bed to the club.", `"Then a owner may let a bed" (needs "an")`],
  ["A grower may bring one guest.", "A owner may bring one guest.", `"A owner may bring one" (needs "an")`],
  ["The fee pays for an oar and the shed.", "The fee pays for an rope and the shed.", `"fee pays for an rope and the shed." (needs "a")`],
  ["Of the club there is a £60 fee.", "Of the club there is a £80 fee.", `"club there is a £80 fee." (needs "an")`],
  ["There is an 8-week wait for the shed.", "There is an 6-week wait for the shed.", `"There is an 6-week wait for" (needs "a")`],
  ["This is the 2nd meeting.", "This is the 3nd meeting.", `"This is the 3nd meeting." (3rd)`],
  ["The class takes 2 hours.", "The class takes 1 hours.", `"class takes 1 hours." (one alone)`],
  ["Of the 4 boats two are let.", "Of the 1 boats two are let.", `"Of the 1 boats two are let." (one alone)`],
  ["The club has 1 boat, and boats are dear.", "The club has 3 boat, and boats are dear.", `"The club has 3 boat, and boats are" (several)`],
])("names what does not fit: %s", async (was, now, words) => {
  expect(await said(rules(now), rules(was))).toEqual([line("the text", words)]);
});

it.each<[was: string, now: string]>([
  ["Phase 2 beds are let to the club.", "Phase 1 beds are let to the club."],
  ["Race 1 uses the short course and Race 2 uses the long one.", "Race 1 uses the long course and Race 2 uses the short one."],
  ["We row twice: race 1 starts at the shed, and race 2 starts at the quay.", "We row twice: race 1 starts at the quay, and race 2 starts at the shed."],
  ["The boat is for a grower.", "The boat is for a user, a one-off, a European, an honest man and a unit."],
  ["The club has a 6 m boat, 12st 4lb of rope and 2 series of races.", "The club has an 8 m boat, 13st 4lb of rope and 1 series of races."],
  ["The shed has a lock.", "The shed has an nginx box, an mkdir note, a chrome lock and a three-way valve."],
  ["Block B opens and point a is the gate.", "Block A opens and point a is the gate, with option a or b."],
  ["Il a donné 2 fois un cours.", "Il a offert 1 fois un cours."],
  ["Das Boot liegt an Steg 2 und ist neu.", "Das Boot liegt an Tischen und ist neu."],
  ["The FAQ is with the club.", "An FAQ, an MBE and an X-ray are with the club, a US one."],
  ["The course is 2 days.", "The 3 day course is 1 day."],
  ["A fee is due, and fees went up.", "Sales of 1,200 divided by the 35 fee is 34, and fees went up."],
  ["The #1 form and the #2 slip are with the club, and forms are free.", "The #2 form and the #1 slips are with the club, and forms are free."],
  ["A bus goes by, and buses are few.", "Take the 40 bus from the quay, or our 7 bus, and buses are few."],
])("says nothing of words that fit: %s", async (was, now) => {
  expect(await said(rules(now), rules(was))).toEqual([]);
});

it("leaves what the file had already, and names it in a workbook's cells", async () => {
  expect(await said(rules("Then a owner may let two beds to the club."), rules("Then a owner may let a bed to the club."))).toEqual([]);
  const book = (words: string): string => { const s = new XSheet("Quay"); s.line(1, 1, [{ v: "Rule" }]); s.line(2, 1, [{ v: words }]); return bookFile("Quay.xlsx", [s]); };
  expect(await said(book("Then a owner may let a bed to the club."), book("Then a grower may let a bed to the club."))).toEqual([line("the workbook", `"Then a owner may let a bed" (needs "an")`)]);
});

it("leaves a line of a PDF that the page's edge cuts in a word, which the next line then seems to go on from", async () => {
  const pdf = (first: string, next: string, right = 540): string => written("Quay.pdf", drawnPdf([[words(72, 72, "Rules of the quay"), ...(first === "" ? [] : [inAny(right - widthInAny(first), 100, `${first}y oar`), inAny(right - widthInAny(first), 114, next)])]]));
  const [begun, next] = ["The club keeps a list of its gear, and the crew is to put down there an", "boat too, and the key goes back to the shed by dusk."];
  expect(await said(pdf(begun, next, 612), pdf("", ""))).toEqual([]);
  expect(await said(pdf(begun.replace("there an", "there an boat or an"), next), pdf("", ""))).toEqual([expect.stringContaining('"down there an boat or any oar boat" (needs "a")')]);
});
