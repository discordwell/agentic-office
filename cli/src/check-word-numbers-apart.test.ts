// ao check on a new caption or heading whose number is not made as the others' are, on a question with both its boxes
// ticked, and on a day in another order than its line asks for.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { table } from "./testing/clauses.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(what: RegExp, now: string, ...old: string[]): Promise<string[]> {
  const { text } = await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && what.test(l));
}
const styled = (style: string, words: string): string => para(words).replace("<w:p>", `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>`);
const DRY = para("The sails hang from the beam until they are dry.");
const run = (inside: string): string => `<w:r>${inside}</w:r>`;
const counted = (n: number, words: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr>${run('<w:t xml:space="preserve">Figure </w:t>')}${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText xml:space="preserve"> SEQ Figure \\* ARABIC </w:instrText>')}${run('<w:fldChar w:fldCharType="separate"/>')}${run(`<w:t>${n}</w:t>`)}${run('<w:fldChar w:fldCharType="end"/>')}${run(`<w:t>: ${words}</w:t>`)}</w:p>`;

it("names a new caption whose number is typed where a field counts the others", async () => {
  const two = [counted(1, "The beam"), DRY, counted(2, "The tar pot"), DRY];
  const was = wordFile("Loft.docx", two.join(""));
  const typed = wordFile("Loft.docx", [...two, styled("Caption", "Figure 3: The needles"), DRY].join(""));
  const LINE = '- the caption "Figure 3: The needles": its number is typed, where a field counts the others: a list of them passes it over, and the next one put in is 3 again. Put a field in the number\'s place, as the others have it (SEQ Figure \\* ARABIC, copied from one of them).';
  expect(await said(/number is typed/u, typed, was)).toEqual([LINE]);
  expect(await said(/number is typed/u, typed)).toEqual([LINE]);
  expect(await said(/number is typed/u, wordFile("Loft.docx", [...two, counted(3, "The needles"), DRY].join("")), was)).toEqual([]);
  // One that stood so, a table's own count, and a sentence of the text.
  expect(await said(/number is typed/u, wordFile("Loft.docx", [...two, styled("Caption", "Figure 3: The needles"), para("They are kept in oil.")].join("")), typed)).toEqual([]);
  expect(await said(/number is typed/u, wordFile("Loft.docx", [...two, styled("Caption", "Table 1: The needles"), para("Figure 2: see above.")].join("")), was)).toEqual([]);
});

const heads = (...all: readonly string[]): string => wordFile("Loft.docx", all.map((h) => styled("Heading1", h) + DRY).join(""));

it("names a new heading without a number among headings with typed ones", async () => {
  const was = heads("What the loft is for", "1. Washing", "2. Mending", "3. Drying");
  expect(await said(/no number/u, heads("What the loft is for", "1. Washing", "2. Mending", "Tarring", "3. Drying"), was)).toEqual([
    '- the text: the new heading "Tarring" has no number, where those of its level have a typed one, as "2. Mending" before it. Give it its number and count on in those after, and in what refers to them.',
  ]);
  expect(await said(/no number/u, heads("What the loft is for", "1. Washing", "2. Mending", "3. Drying", "Tarring", "Folding"), was)).toEqual([
    expect.stringContaining('the new headings "Tarring" and "Folding" have no number, where those of their level have a typed one, as "3. Drying" before them. Give them their numbers'),
  ]);
});

it("says nothing of a heading before the first number, of one that often has none, of one that stood, or where the file mixes them", async () => {
  const was = heads("1. Washing", "2. Mending", "3. Drying");
  expect(await said(/no number/u, heads("What the loft is for", "1. Washing", "2. Mending", "3. Drying", "Appendix: tar"), was)).toEqual([]);
  expect(await said(/no number/u, heads("1. Washing", "2. Mending", "3. Drying", "4. Tarring"), was)).toEqual([]);
  const mixed = heads("1. Washing", "2. Mending", "3. Drying", "Keys");
  expect(await said(/no number/u, heads("1. Washing", "2. Mending", "Tarring", "3. Drying", "Keys"), mixed)).toEqual([]);
});

it("names a question with both its boxes ticked, in the text and in a table's row", async () => {
  const form = (own: string, a: string, b: string): string => wordFile("Berth.docx", `${para(`Have you a boat of your own? ${own}`)}${table(["Do you need a key?", a, b].map((w) => para(w)))}${DRY}`);
  const was = form("☐ Yes ☐ No", "☐ Yes", "☐ No");
  expect(await said(/both ticked/u, form("☒ Yes ☒ No", "☒ Yes", "☒ No"), was)).toEqual([
    '- the line "Have you a boat of your own? ☒ Yes ☒ No": Yes and No are both ticked. Leave the tick at the one that is meant; where nothing says which, take both off and ask in your reply. 1 more like it: the line "Do you need a key? | ☒ Yes | ☒ No".',
  ]);
  expect(await said(/both ticked/u, form("☒ Yes ☐ No", "☐ Yes", "☒ No"), was)).toEqual([]);
  expect(await said(/both ticked/u, form("Yes ☐ No ☒", "Yes ☒", "No ☒"), was)).toHaveLength(1);
  expect(await said(/both ticked/u, form("☒ Yes ☒ No", "☐ Yes", "☒ No"), form("☒ Yes ☒ No", "☐ Yes", "☐ No"))).toEqual([]);
});

it("names a day in another order than its line, its row or its column asks for", async () => {
  const form = (line: string, beside: string, under: string): string =>
    wordFile("Berth.docx", `${para(`First day (dd/mm/yyyy): ${line}`)}${table(["Last day (dd/mm/yyyy)", beside].map((w) => para(w)))}${DRY}${table(["Boat", "Paid on (MM/DD/YYYY)"].map((w) => para(w)), ["Curlew", under].map((w) => para(w)))}`);
  const was = form("", "", "");
  expect(await said(/asks for/u, form("2031-05-31", "09/30/2031", "31/05/2031"), was)).toEqual([
    '- the line "First day (dd/mm/yyyy): 2031-05-31": "2031-05-31" stands there, where the form asks for dd/mm/yyyy. Write the day in that order. 1 more like it: the line "Last day (dd/mm/yyyy) | 09/30/2031".',
    expect.stringContaining('the line "Curlew | 31/05/2031": "31/05/2031" stands there, where the form asks for MM/DD/YYYY.'),
  ]);
  expect(await said(/asks for/u, form("31/05/2031", "05/09/2031", "05/31/2031"), was)).toEqual([]);
  expect(await said(/asks for/u, form("2031-05-31", "", ""), form("2031-05-31", "", ""))).toEqual([]);
});
