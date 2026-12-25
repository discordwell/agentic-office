// The line at a turn's end for words that a reply gives as what a document says now and that stand in none: which
// replies are read so, and where the words may stand. That the turn is held for it is in check-copies.test.ts.
import { afterEach, describe, expect, it } from "vitest";
import { notAsTold } from "./check/not-as-told.ts";
import { bookFile, narrowText } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Reviewer" w:date="2031-04-02T09:00:00Z"';
const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const text = (body: string): string => wordFile("Moorings.docx", `${para("Boats are moored by the season.")}${body}`);
const told = (reply: string, file: string, others: readonly string[] = [], written: readonly string[] = []): number => notAsTold([file], others, () => written, reply, () => "it").length;

describe("words that a reply gives as what the text says now", () => {
  const plain = (): string => text(para("The chain is laid at low water."));
  it.each([
    ["says", 'Clause 2 now says "the chain is laid at high water".', 1],
    ["changed to", "I changed “at low water” to “at high water only”.", 1],
    ["changed it to", '- Tides: the note said "at low water". I have changed it to "at high water only".', 1],
    ["stands there", 'Clause 2 now reads "the chain is laid at low water".', 0],
    ["in a file's name", 'The title now reads "Moorings.docx".', 0],
    ["only thought of", 'It could be changed to "at high water only", or, if it now reads "at high water only", left.', 0],
    ["advice", 'Change it to "at high water only" if you like.', 0],
    ["too few words", 'The tick now reads "high water".', 0],
    ["left out", 'It now reads "the chain … at high water".', 0],
    ["a label that Word counts", 'It now reads "Appendix C: the chain is laid at low water".', 0],
    ["a letter that Word counts", 'It now reads "(b) The chain is laid at low water".', 0],
    ["another number", 'It now reads "Chain is laid at 14 low water".', 0],
  ])("%s", (_, reply, lines) => {
    expect(told(reply, plain())).toBe(lines);
  });

  it("are found where a change is tracked, its struck words between them or left, and across two pieces of a line", () => {
    const at = `<w:p>${run("The chain is laid at ")}<w:del w:id="1" ${BY}><w:r><w:delText xml:space="preserve">low</w:delText></w:r></w:del><w:ins w:id="2" ${BY}>${run("hi")}${run("gh")}</w:ins>${run(" water &amp; checked.")}</w:p>`;
    const file = text(at);
    expect(told('It now says "laid at high water & checked".', file)).toBe(0);
    expect(told('It now says "laid at neap tides & checked".', file)).toBe(1);
  });

  it("are found in a deck's boxes and names, and in another document that was there", () => {
    const deck = written("Moorings.pptx", smallDeck("Moorings by the season", [{ layout: "Title Only", pieces: [titleOf("Tides"), boxOf("The chain at low water", 3, "Laid by hand")] }]));
    expect(told('The alt text now reads "the chain at low water".', deck)).toBe(0);
    expect(told('The title now reads "Moorings by the season".', deck)).toBe(0);
    expect(told('Slide 1 now reads "the chain is laid".', deck)).toBe(1);
    expect(told('Slide 1 now reads "the chain is laid".', deck, [plain()])).toBe(0);
  });

  it("are found in a page of text that the session wrote or that the reply names", () => {
    const page = written("moorings.html", new TextEncoder().encode("<p>The chain is laid <b>at high</b> water.</p>"));
    const reply = 'The heading now says "laid at high water".';
    expect(told(reply, plain())).toBe(1);
    expect(told(reply, plain(), [], [page])).toBe(0);
    expect(told(`In ${page}: ${reply}`, plain())).toBe(0);
  });

  it("are not looked for where the turn changed a workbook, which shows a value in many forms", () => {
    expect(told('The dates now read "2 January 2031".', bookFile("Tides.xlsx", [narrowText()]))).toBe(0);
  });
});
