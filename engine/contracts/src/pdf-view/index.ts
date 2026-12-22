// @agentic-office/contracts/pdf-view: the fb and plain renderers of the PDF projection, find and render
// results, and the PDF branches the result renderers call for receipts and cards.
export { renderPdfCard } from "./card.ts";
export { renderPdfFind } from "./find.ts";
export { fieldText, kindText } from "./form.ts";
export { firstLine, hiddenText } from "./header.ts";
export { fileLine, marked, wordsOfLine } from "./pages.ts";
export { renderPdfProjection } from "./read.ts";
export { annotatedRevision, pdfAppliedLines, WITHDRAWN_WORDS } from "./receipt.ts";
export { renderPdfRender } from "./render.ts";
export { andList, choiceText, choiceWord, FB_VIEW, ONE_LAYER, plural } from "./words.ts";
