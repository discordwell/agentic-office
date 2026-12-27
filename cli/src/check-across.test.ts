// ao check on what several sentences, paragraphs or rows of a text make of each other, once one of them was changed
// alone: a deadline counted from the letter's date, a deposit and the rest of a price, "of these", £40 a month.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { isSure } from "./check/turn-end.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (lines: readonly string[]): string => wordFile("Quay.docx", lines.map((l) => para(l)).join(""));
async function said(now: readonly string[], old: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ")).map((l) => l.replace(/ Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply\.$/u, ""));
}
const PRICE = ["The price of the skiff is £5,000.", "A deposit of 20%, £1,000, is due at once.", "The rest, £4,000, is due when she is afloat."];

it.each<[name: string, old: readonly string[], now: readonly string[], shows: readonly string[]]>([
  ["a deadline by the letter's date", ["3 May 2027", "Please answer within 14 days of the date of this letter, by 17 May 2027."], ["10 May 2027", "Please answer within 14 days of the date of this letter, by 17 May 2027."], ['"17 May 2027" was 14 days after 3 May 2027, and from 10 May 2027 it is 7 days, not 14 days.']],
  ["an end by the start of the paragraph before", ["The let begins on 1 June 2027.", "It runs for two years and ends on 31 May 2029."], ["The let begins on 1 September 2027.", "It runs for two years and ends on 31 May 2029."], ['"31 May 2029" was two years after 1 June 2027, and from 1 September 2027 it is 639 days, not two years.']],
  ["a deposit and the rest by the price", PRICE, ["The price of the skiff is £6,000.", ...PRICE.slice(1)], ['"£1,000" was 20% of £5,000, and 20% of £6,000 is £1,200.', '"£4,000" was £5,000 less £1,000, and £6,000 less £1,000 is £5,000.']],
  ["a deposit by its share", PRICE.slice(0, 2), [PRICE[0] ?? "", "A deposit of 25%, £1,000, is due at once."], ['"£1,000" was 20% of £5,000, and 25% of £5,000 is £1,250.']],
  ["the rest by the deposit", PRICE, [PRICE[0] ?? "", "A deposit of 25%, £1,250, is due at once.", PRICE[2] ?? ""], ['"£4,000" was £5,000 less £1,000, and £5,000 less £1,250 is £3,750.']],
  ["parts by their number", ["The club has 14 boats.", "Of these 9 are skiffs and 5 are gigs."], ["The club has 16 boats.", "Of these 9 are skiffs and 5 are gigs."], ['"16" was "14", and 9 and 5 make 14.']],
  ["an amount a month by the one a year", ["The dues are £480 a year.", "Most members pay £40 a month by standing order."], ["The dues are £600 a year.", "Most members pay £40 a month by standing order."], ['"£40 a month" was £480 a year, and £600 a year is £50 a month.']],
  ["a time by the one before", ["The gates open at 18:30.", "We begin half an hour later, at 19:00."], ["The gates open at 18:00.", "We begin half an hour later, at 19:00."], ['"half an hour later" was said of 18:30 and 19:00, and 18:00 and 19:00 are 60 minutes apart.']],
])("names %s", async (_, old, now, shows) => {
  const all = await said(now, old);
  expect(all.map((l) => l.replace(/^- the text \(.*?\): (?=")/u, ""))).toEqual(shows);
});

it("names a due date in a table of labels, by its terms and the date of the invoice", async () => {
  const cell = (words: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(words)}</w:tc>`;
  const invoice = (date: string, due: string): string => wordFile("Invoice.docx", `${para("Invoice 2041")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[["Invoice date", date], ["Terms", "30 days"], ["Due", due]].map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>${para("Thank you for rowing with us.")}`);
  const of = async (now: string, old: string): Promise<string[]> => (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.includes(" after "));
  expect(await of(invoice("17 May 2027", "2 June 2027"), invoice("3 May 2027", "2 June 2027"))).toEqual([expect.stringContaining('"2 June 2027" was 30 days after 3 May 2027, and from 17 May 2027 it is 16 days, not 30 days')]);
  expect(await of(invoice("17 May 2027", "16 June 2027"), invoice("3 May 2027", "2 June 2027"))).toEqual([]);
});

it("says nothing where all were changed together, or where they never made each other", async () => {
  expect(await said(["The price of the skiff is £6,000.", "A deposit of 20%, £1,200, is due at once.", "The rest, £4,800, is due when she is afloat."], PRICE)).toEqual([]);
  expect(await said(["The price of the skiff is £6,000.", "A deposit of 20%, £900, is due at once."], ["The price of the skiff is £5,000.", "A deposit of 20%, £900, is due at once."])).toEqual([]);
  expect(await said(["10 May 2027", "Please answer within 14 days, by 20 May 2027."], ["3 May 2027", "Please answer within 14 days, by 20 May 2027."])).toEqual([]);
  expect(await said(["The dues are £600 a year.", "A locker costs £25 a month."], ["The dues are £480 a year.", "A locker costs £25 a month."])).toEqual([]);
});

it("holds a stronger model's turn for them, as it does for a sentence that contradicts itself", () => {
  expect(isSure({ key: "untrue said p1 4", rank: 1 })).toBe(true);
  expect(isSure({ key: "untrue letter greets p1 Dear Ms Berg", rank: 1 })).toBe(false);
});

it("lets a row put in above two others take its part in what they left", async () => {
  const cell = (words: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(words)}</w:tc>`;
  const purse = (left: string, ...more: readonly (readonly [string, string])[]): string =>
    wordFile("Purse.docx", `${para("What came in and went out.")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[["What", "Amount"], ...more, ["Taken in", "£9,250"], ["Paid out", "£8,400"], ["Left over", left]].map((r) => `<w:tr>${r.map((c) => cell(c ?? "")).join("")}</w:tr>`).join("")}</w:tbl>`);
  const of = async (now: string): Promise<string[]> => (await runAo(["check", now, "--against", purse("£850")], { PATH: "" })).text.split("\n").filter((l) => l.includes(" less "));
  expect(await of(purse("£2,050", ["Brought forward", "£1,200"]))).toEqual([]);
  expect(await of(purse("£2,050"))).toEqual([expect.stringContaining('"£2,050" was "£850", and £9,250 less £8,400 is £850.')]);
});
