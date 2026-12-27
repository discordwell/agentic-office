// Words that a replacement left twice, or left out, in a Word file, a deck, a workbook or a PDF; and, but for the lines of
// a PDF, which end where the page does, other slips of the pen.
import { every, printedTexts, slips, stutters, wordTexts, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { plainText } from "@agentic-office/service/core/pieces";
import type { BookLook, DeckLook, PdfLook, WordLook } from "./parts.ts";

const deckTexts = ({ deck }: DeckRead): string[] =>
  deck.slides.flatMap((s) => [...every(s.pieces).flatMap((p) => [p.text, ...(p.table?.rows ?? []).flatMap((r) => r.cells.map((c) => c.text))]), s.notes?.body ?? null].flatMap((t) => t?.paragraphs ?? []).map((x) => plainText(x).trim()));
const typedIn = ({ model }: BookLook["now"]): string[] => model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r)).flatMap((c) => (c.input.kind === "text" && c.formula === null ? [c.input.s] : [])));

const amiss = (at: string, was: readonly string[], now: readonly string[]): Finding[] => [...stutters(at, was, now), ...slips(at, was, now)];
export const stuttersInWord = ({ was, now }: WordLook): Finding[] => amiss("the text", was === null ? [] : wordTexts(was), wordTexts(now));
export const stuttersInDeck = ({ was, now }: DeckLook): Finding[] => amiss("the slides", was === null ? [] : deckTexts(was), deckTexts(now));
export const stuttersInBook = ({ was, now }: BookLook): Finding[] => amiss("the workbook", was === null ? [] : typedIn(was), typedIn(now));

/** Words drawn twice over one another, "TThhee rreenntt": another matter, or a bold of the page's own. */
const DRAWN_TWICE = /(\p{L})\1(\p{L})\2(\p{L})\3/u;
/** Of a PDF by its pages, held against the one before: alone, one prints a list's letters and a bold set twice among its words. */
export function stuttersInPdf({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const had = printedTexts(was).flatMap((p) => p.texts);
  return printedTexts(now).flatMap(({ at, texts }) => stutters(at, had, texts.filter((t) => !DRAWN_TWICE.test(t))));
}
