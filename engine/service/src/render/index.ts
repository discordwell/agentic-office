// The render service, through the service's main export: the one conversion client, the render check's pure rules,
// the drawing of pages (renderPages), the deck's copy and the Word file's that LibreOffice draws, the cache a host wraps its converter in, and
// the OOXML conversion of a legacy or OpenDocument file; and pictures in print colours, turned for a drawing.
export { cachedConverter } from "./cache.ts";
export { officeConverter, ROUTE, type ConvertInput, type OfficeConverter } from "./convert.ts";
export { drawnDeck } from "./deck-copy.ts";
export { linesOfPages, openDrawing, renderPages, type DrawAsk, type DrawDeps, type LinedFile } from "./draw.ts";
export { ooxmlConverter, ooxmlWhenFree, type OoxmlConverter, type OoxmlResult } from "./ooxml.ts";
export {
  comparePages,
  firstEditedPage,
  type EditedBlocks,
  type PlacedBlock,
  type Renders,
} from "./pages.ts";
export type { ConvertRequest, ConvertTransport, FormField, TransportAnswer } from "./ports.ts";
export { printColours, printedPart, printWords, type PrintColours } from "../core/pdf/pictures/index.ts";
export { screenConverter, screenCopy, screenPictures, type TurnedPictures } from "./screen-colours.ts";
export {
  DOCUMENT_FIELD,
  exportOptions,
  OPTIONS_FIELD,
  REFUSED_STATUSES,
  TARGETS,
  type PdfMark,
  type TargetRow,
} from "./targets.ts";
export { wordConverter } from "./word-copy.ts";
