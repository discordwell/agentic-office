// What somebody changed in a document between two versions of it, and what of that a third has not.
import { writeFileSync, mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { handChanges, handLost } from "./check/by-hand.ts";
import { limitOf } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const env = process.env;
const changed = (a: string, b: string): Promise<string[] | null> => handChanges(a, b, env, limitOf(env));
const lost = async (a: string, b: string, c: string): Promise<string[] | undefined> => (await handLost(a, b, c, env, limitOf(env)))?.map((f) => `${f.at}: ${f.seen}`);
const GONE = "somebody else changed this after your last turn, and the file has it no more";

it("names a price, a remark and a sentence that a script wrote over, and none that it kept", async () => {
  const quote = (rate: number, days: number, ...more: string[]): string => {
    const s = new XSheet("Quote");
    [["Slip", 3, 176], ["Terrace", 3, rate], ["Rail", days, 190]].forEach(([work = "", n = 0, r = 0], i) => s.line(i + 2, 1, [{ v: work }, { v: n }, { v: r }, { f: `B${i + 2}*C${i + 2}`, v: Number(n) * Number(r) }]));
    s.line(1, 1, ["Work", "Days", "Rate", "Amount"].map((v) => ({ v })));
    more.forEach((v, i) => s.line(7 + i, 1, [{ v }]));
    return bookFile("Quote.xlsx", [s]);
  };
  const [was, now] = [quote(176, 2), quote(149.5, 2, "Without scaffolding.")];
  // The amounts follow by their formulas: they are nobody's change.
  expect(await changed(was, now)).toEqual(['sheet "Quote": C3 ("Terrace", Rate): 176 is now 149.5', 'sheet "Quote": the row "Without scaffolding." is new in row 7']);
  expect(await lost(was, now, quote(176, 4))).toEqual([`sheet "Quote": ${GONE}: C3 ("Terrace", Rate): 149.5 is 176 again; "Without scaffolding." is not there`]);
  expect(await lost(was, now, quote(149.5, 4, "Without scaffolding.", "Valid until May."))).toEqual([]);
});

it("names a paragraph taken out of a letter that has come back", async () => {
  const letter = (...lines: string[]): string => wordFile("Letter.docx", lines.map((t) => para(t)).join(""));
  const [open, fee, call] = ["The boats go up on 3 October, before the first storms come.", "The fee for the winter is 240 euros, payable by the end of September.", "Call the harbour office."];
  const [was, now] = [letter(open, fee, call), letter(open, fee.replace("240", "260"))];
  expect(await changed(was, now)).toEqual(['the text: in "The fee for the winter is 240 euros, pa…" "is 240 euros" is now "is 260 euros"', `the text: "${call}" is gone`]);
  expect(await lost(was, now, letter(open.replace("3 October", "5 October"), fee, call))).toEqual([`the text: ${GONE}: "is 260 euros" is "is 240 euros" again; "${call}", which they took out, stands there again`]);
  expect(await lost(was, now, letter(open.replace("3 October", "5 October"), fee.replace("240", "260")))).toEqual([]);
});

it("names a slide that was put in, and slides put back in their old order", async () => {
  const slide = (title: string, words: string) => ({ layout: "Title and Content" as const, pieces: [titleOf(title), contentOf([words])] });
  const [sheds, costs, dates] = [slide("Sheds", "Three sheds and one crane"), slide("What it costs", "240 euros for a winter"), slide("Dates", "Out of the water by 3 October")];
  const deck = (...slides: Parameters<typeof smallDeck>[1]): string => {
    const at = join(mkdtempSync(join(tmpdir(), "ao-by-hand-")), "Yard.pptx");
    writeFileSync(at, smallDeck("Yard", slides));
    return at;
  };
  const who = { layout: "Title Only" as const, pieces: [titleOf("Who to call"), boxOf("Names", 2, "Aske Fennimore, at the office")] };
  const [was, now] = [deck(sheds, costs, dates), deck(dates, sheds, costs, who)];
  expect(await changed(was, now)).toEqual(['slide 4 "Who to call" is new', "the file: a slide was moved"]);
  expect(await lost(was, now, deck(sheds, costs, dates))).toEqual([`slide 4 "Who to call": ${GONE}: all of it is not there`, `the file: ${GONE}: the slides stand in the old order again, and not in theirs`]);
});

it("names words set in bold and cells filled by hand, that a file made anew has plain", async () => {
  const letter = (fee: string, open: string): string => wordFile("Letter.docx", `<w:p><w:r><w:t xml:space="preserve">The fee is </w:t></w:r>${fee}</w:p>${para(open)}`);
  const [plain, bold] = ["", "<w:rPr><w:b/></w:rPr>"].map((look) => `<w:r>${look}<w:t>240 euros</w:t></w:r>`);
  const [was, now] = [letter(plain ?? "", "The shed opens at eight."), letter(bold ?? "", "The shed opens at eight.")];
  expect(await changed(was, now)).toEqual(['the text: in "The fee is 240 euros" "240 euros" is bold now']);
  expect(await lost(was, now, letter(plain ?? "", "The shed opens at nine."))).toEqual([`the text: ${GONE}: in "The fee is 240 euros" "240 euros" is not bold any more`]);
  expect(await lost(was, now, letter(bold ?? "", "The shed opens at nine."))).toEqual([]);
});
