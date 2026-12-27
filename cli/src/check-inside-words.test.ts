// ao check on words that a replacement went into: "cash" that became "celm" where a script put "Elm" for "Ash" wherever
// the letters stood, in a Word file, a workbook, a deck and a PDF. A replacement of whole words is not named, nor one
// that goes with the word it stands in.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { checkLines } from "./testing/check-lines.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { linkedFile, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const TEXT = ["Ash Ferries runs the crossing from the quay.", "Fares are taken in cash, and the crew washes the deck each evening."];
/** The replacement as a script makes it, with no look at where a word begins or ends. */
const anywhere = (t: string, from: string, to: string): string => t.replaceAll(from, to).replaceAll(from.toLowerCase(), to.toLowerCase());
const ELM = TEXT.map((t) => anywhere(t, "Ash", "Elm"));
const line = (at: string): string =>
  `- ${at}: "Elm" went into other words as it took the place of "Ash": "cash" is "celm" now and "washes" is "welmes" now. Put those words back, and replace whole words alone (Python: re.sub(r"\\bAsh\\b", "Elm", text)).`;

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const letter = (texts: readonly string[]): string => linkedFile("Crossing.docx", texts.map((t) => par(run(t))).join(""), {});

it("names them in a Word file, a workbook, a deck and a PDF", async () => {
  expect(await findings(letter(ELM), letter(TEXT))).toEqual([line("the text")]);

  const book = (texts: readonly string[]): string => {
    const s = new XSheet("Crossing");
    s.cols.push({ min: 1, max: 1, width: 80 });
    texts.forEach((v, k) => s.line(k + 1, 1, [{ v }]));
    return bookFile("Crossing.xlsx", [s]);
  };
  expect(await findings(book(ELM), book(TEXT))).toEqual([line("the workbook")]);

  const deck = (texts: readonly string[]): Uint8Array => smallDeck("Crossing", [{ layout: "Title Only", pieces: [titleOf("The crossing"), ...texts.map((t, k) => boxOf(`Text ${k + 2}`, 3 + k, t))] }]);
  expect(await checkLines(deck(ELM), deck(TEXT))).toEqual([line("the slides")]);

  const page = (texts: readonly string[]): string => written("Crossing.pdf", drawnPdf([texts.map((t, k) => words(72, 90 + 20 * k, t))]));
  expect(await findings(page(ELM), page(TEXT))).toEqual([line("the pages")]);
});

it("names a code that went into longer ones, and beside a word in which it stands the names that begin with it", async () => {
  const codes = ["Answer Q1 first.", "Q10 and Q11 may wait."];
  expect(await findings(letter(codes.map((t) => t.replaceAll("Q1", "Q2"))), letter(codes))).toEqual([expect.stringContaining('"Q2" went into other words as it took the place of "Q1": "Q10" is "Q20" now and "Q11" is "Q21" now.')]);
  const names = [...TEXT, "Ashmere is the next stop."];
  expect(await findings(letter(names.map((t) => anywhere(t, "Ash", "Elm"))), letter(names))).toEqual([expect.stringContaining('"cash" is "celm" now, "washes" is "welmes" now and "Ashmere" is "Elmmere" now.')]);
});

it("says nothing of whole words replaced, of words bent with the new one, or of words made of two", async () => {
  expect(await findings(letter(TEXT.map((t) => t.replace(/\bAsh\b/gu, "Elm"))), letter(TEXT))).toEqual([]);
  const crew = ["The manager signs first.", "Managers meet on Monday, and each manager's list goes to the submanager.", "Waterside is the next stop for Water Ferries."];
  const swapped = crew.map((t) => anywhere(anywhere(t, "Manager", "Leader"), "Water", "River"));
  expect(await findings(letter(swapped), letter(crew))).toEqual([]);
});

it("ends soon where a cell held as many letters as fit in one, as the bytes of a picture do", async () => {
  const bytes = Array.from({ length: 32_767 }, (_, k) => String.fromCharCode(97 + ((k * k + 7 * k) % 26))).join("");
  const book = (first: string): string => {
    const s = new XSheet("Crossing");
    [first, ...TEXT].forEach((v, k) => s.line(k + 1, 1, [{ v }]));
    return bookFile("Crossing.xlsx", [s]);
  };
  const begun = Date.now();
  await findings(book("Tern"), book(bytes));
  expect(Date.now() - begun).toBeLessThan(20_000);
});
