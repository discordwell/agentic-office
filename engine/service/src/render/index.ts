// The render service, through the service's main export: the one conversion client, the render check's pure rules,
// the drawing of pages (renderPages), the deck's copy LibreOffice draws, the cache a host wraps its converter in, and
// the OOXML conversion of a legacy or OpenDocument file.
export { cachedConverter } from "./cache.ts";
export { officeConverter, ROUTE, type ConvertInput, type OfficeConverter } from "./convert.ts";
export { drawnDeck } from "./deck-copy.ts";
export { linesOfPages, openDrawing, renderPages, type DrawDeps, type LinedFile } from "./draw.ts";
export { ooxmlConverter, ooxmlWhenFree, type OoxmlConverter, type OoxmlResult } from "./ooxml.ts";
export {
  comparePages,
  firstEditedPage,
  type EditedBlocks,
  type PlacedBlock,
  type Renders,
} from "./pages.ts";
export type { ConvertRequest, ConvertTransport, FormField, TransportAnswer } from "./ports.ts";
export {
  DOCUMENT_FIELD,
  exportOptions,
  OPTIONS_FIELD,
  REFUSED_STATUSES,
  TARGETS,
  type PdfMark,
  type TargetRow,
} from "./targets.ts";
