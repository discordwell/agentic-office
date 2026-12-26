// Words that a replacement went into, in each kind of file.
import { deckLines, insideWords, pdfLines, wordLines, wordRead, type Finding, type LinesPart } from "@agentic-office/service/ao/check";
import type { BookLook, DeckLook, PdfLook, WordLook } from "./parts.ts";

const saidIn = (parts: readonly LinesPart[]): string[] => parts.flatMap((p) => p.lines.map((l) => l.said));
const typedIn = ({ model }: BookLook["now"]): string[] => [...new Set(model.sheets.flatMap((s) => s.cells.rowNumbers().flatMap((r) => s.cells.row(r)).flatMap((c) => (c.input.kind === "text" && c.formula === null ? [c.input.s] : []))))];

export const insideWordsInBook = ({ was, now }: BookLook): Finding[] => (was === null ? [] : insideWords("the workbook", typedIn(was), typedIn(now)));
export const insideWordsInWord = ({ was, now }: WordLook): Finding[] => (was === null ? [] : insideWords("the text", saidIn(wordLines.parts(wordRead(was))), saidIn(wordLines.parts(wordRead(now)))));
export const insideWordsInDeck = ({ was, now }: DeckLook): Finding[] => (was === null ? [] : insideWords("the slides", saidIn(deckLines.parts(was)), saidIn(deckLines.parts(now))));
export const insideWordsInPdf = ({ was, now }: PdfLook): Finding[] => (was === null ? [] : insideWords("the pages", saidIn(pdfLines.parts(was)), saidIn(pdfLines.parts(now))));
