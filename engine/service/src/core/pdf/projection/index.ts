// core/pdf/projection: the PDF as the agent reads it. projectPdf builds pdf_read's projection value for a window of
// the model and its text in the arm's view; findPdf runs pdf_find's seven query kinds; renderPdfPages draws page
// images with marks. shownValue is the one way a field's value is printed, which receipts use too.
export { pdfFacts, type FactsContext } from "./facts.ts";
export { fieldLine, formatText, kindOf, NO_LABEL, viewName } from "./fields.ts";
export { FIND_LIMIT, findPdf, type PdfFindContext, type PdfFindResult } from "./find.ts";
export { lineText, pageView, placeOf } from "./pages.ts";
export { decodePng, encodePng, type Pixels } from "./png.ts";
export { projectPdf, type PdfReadContext, type PdfReadResult } from "./read.ts";
export {
  imageTokens,
  RENDER_LONG_SIDE,
  renderPdfPages,
  type PdfRenderContext,
  type PdfRenderResult,
} from "./render.ts";
export { drawnValue, formatted, isBox, shownValue } from "./shown.ts";
export { spansText } from "./spans.ts";
export { noteLineOf, readPieces } from "./views.ts";
