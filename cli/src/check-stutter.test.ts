// ao check on sentences that a replacement left with a word or a mark twice, or with an empty place where words went, in
// a Word file, a workbook and a deck; and on words that are meant to stand twice.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { begin, fld, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("have a slip in them"));
}
const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const line = (at: string, ...words: string[]): string =>
  `- ${at}: the new words have a slip in them, a word or a mark twice or an empty place: ${listed(words.map((w) => `"${w}"`))}. Take out what is too much, and write what an empty place lacks or take that out.`;

const LET = "The slip is let by Orchard in the spring.";
const letter = (...lines: string[]): string => wordFile("Slip.docx", lines.map((l) => para(l)).join(""));

it("names a word, a full stop and a comma that a replacement left twice, and brackets it left empty", async () => {
  const old = (): string => letter(LET, "The key goes back to the office.", "Bring ropes, tar, paint and a brush.", "The rates are in a list (see the board).");
  const now = letter("The slip is let by Orchard Marine Marine in the spring.", "The key goes back to the the harbour office.", "Bring ropes, , paint and a brush.", "The rates are in a list ().");
  const named = letter("The slip is let by Orchard Marine in the spring.", "The key goes back to the harbour office.");
  expect(await said(now, old())).toEqual([line("the text", "goes back to the the harbour office.", "Bring ropes, , paint and a", "are in a list ().")]);
  expect(await said(named, old())).toEqual([]);
});

it("names a word that stands twice where the file had it once between the same words", async () => {
  expect(await said(letter("The slip is let by Orchard Orchard in the spring."), letter(LET))).toEqual([line("the text", "slip is let by Orchard Orchard in the spring.")]);
  expect(await said(letter("The slip is let by Orchard Ltd.."), letter(LET))).toEqual([line("the text", "by Orchard Ltd..")]);
});

it("does not name words that are meant to stand twice, a field between two marks, or what the file had already", async () => {
  const field = `<w:p>${run("The rates are in a list (")}${begin(" REF Rates \\h ")}${run("Table 2")}${fld("end")}${run(").")}</w:p>`;
  expect(await said(wordFile("Slip.docx", para("They had had the slip since May, and Walla Walla is far away.") + field), letter(LET))).toEqual([]);
  expect(await said(letter("The the slip is let.", LET, "And the the gate is shut."), letter("The the slip is let."))).toEqual([]);
  expect(await said(letter("The gate calls openSlip (), then shut_slip () and the gate. Open (), or func () { open }."), letter(LET))).toEqual([]);
  expect(await said(letter("Write each as [XX, , depth, 4 m] in the list."), letter(LET))).toEqual([]);
  expect(await said(letter("boat_day day Yes Yes No"), letter("boat_day Yes No"))).toEqual([]);
});

it("leaves brackets for a tick, two and more in a row, and names one left empty", async () => {
  expect(await said(letter(LET, "I will come to the meeting: Yes ( )  No ( )"), letter(LET))).toEqual([]);
  expect(await said(letter(LET, "I will come to the meeting (see the ( ) board)."), letter(LET))).toEqual([line("the text", "meeting (see the ( ) board).")]);
  expect(await said(letter("The skiffs () and the gigs () are let."), letter("The skiffs (six) and the gigs (two) are let."))).toEqual([line("the text", "The skiffs () and the gigs", "and the gigs () are let.")]);
});

it("leaves the slips of a long list brought into a workbook as a sheet of its own, and names those of a short one", async () => {
  const book = (rows: number | null): string => {
    const s = new XSheet("Dues");
    s.line(1, 1, [{ v: "Boat" }]);
    const list = new XSheet("Register");
    for (let r = 1; r <= (rows ?? 0); r++) list.line(r, 1, [{ v: `Mooring ${r}` }, { v: r === 7 ? "Let to the the Heron Rowers , by the year" : `Let to boat ${r}` }]);
    return bookFile("Dues.xlsx", rows === null ? [s] : [s, list]);
  };
  const all = async (now: string): Promise<string[]> => (await runAo(["check", now, "--against", book(null)], { PATH: "" })).text.split("\n").filter((l) => l.includes("the new words have a slip"));
  expect(await all(book(400))).toEqual([]);
  expect(await all(book(40))).toEqual([expect.stringContaining('"Let to the the Heron Rowers"'), expect.stringContaining("a space before the mark")]);
});

it("leaves the name of a mark that is said again of what it is set to, and what a program closes two parts with", async () => {
  expect(await said(letter('Write &lt;berth berth="4"/> for each slip.'), letter('Write &lt;slip berth="4"/> for each slip.'))).toEqual([]);
  expect(await said(letter("if (free) then moor else wait endif endif"), letter("if (free) then moor else wait endif"))).toEqual([]);
});

it("names them in a cell and on a slide", async () => {
  const book = (note: string): string => { const s = new XSheet("Slip"); s.line(1, 1, [{ v: "Note" }]); s.line(2, 1, [{ v: note }]); return bookFile("Slip.xlsx", [s], []); };
  expect(await said(book("Let by Orchard Ltd Ltd in the spring"), book("Let by Orchard in the spring"))).toEqual([line("the workbook", "by Orchard Ltd Ltd in the spring")]);
  const deck = (note: string): string => written("Slip.pptx", smallDeck("Slip", [{ layout: "Title and Content", pieces: [titleOf("The slip"), boxOf("Note", 3, note)] }]));
  expect(await said(deck("It is let by the the harbour office."), deck("It is let by the office."))).toEqual([line("the slides", "It is let by the the harbour office.")]);
});
