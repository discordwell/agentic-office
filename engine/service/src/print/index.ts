// print: a Word file, workbook or deck drawn as PDF pages with the print settings a person asks for. LibreOffice
// draws through the host's converter; ao places a handout's slides and rules its lines.
export type { DrawRefused } from "./convert.ts";
export { paperFor, type DeckDrawn } from "./deck.ts";
export { drawSource, type Drawn, type DrawnResult, type KindDrawn } from "./draw.ts";
export type { FaceSwap } from "./fonts.ts";
export type { Lacking } from "./held.ts";
export type { SheetPages, Unstored, WorkbookDrawn } from "./sheet.ts";
export { PRINT_FORMS, printKind, printWords, readPrint, type PrintKind, type PrintRead } from "./words.ts";
export { wordLook, type Look } from "./word-look.ts";
export type { WordDrawn } from "./word.ts";
