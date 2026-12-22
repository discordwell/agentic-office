// print: a Word file, workbook or deck drawn as PDF pages with the print settings a person asks for. LibreOffice
// draws through the host's converter; ao places a handout's slides and rules its lines, and sets pictures on pages.
export type { DrawRefused } from "./convert.ts";
export { paperFor, type DeckDrawn } from "./deck.ts";
export { drawSource, type Drawn, type DrawnResult, type KindDrawn } from "./draw.ts";
export type { FaceOff, FaceSwap } from "./fonts.ts";
export type { Lacking } from "./held.ts";
export {
  drawPicture,
  paperOfPages,
  paperOfPdf,
  paperOfPicture,
  placePicture,
  type PictureDrawn,
  type PicturePage,
  type PictureSettings,
  type ReadPicture,
} from "./picture.ts";
export { readPicture } from "../core/pdf/pictures/index.ts";
export type { SheetPages, Unstored, WorkbookDrawn } from "./sheet.ts";
export { sheetLook } from "./sheet-look.ts";
export { lackedOf } from "./sheet-values.ts";
export { PRINT_FORMS, printKind, printWords, readPrint, type PrintKind, type PrintRead } from "./words.ts";
export { wordLook, type Look } from "./word-look.ts";
export { wordEquations, wordFacesOff, type WordDrawn } from "./word.ts";
