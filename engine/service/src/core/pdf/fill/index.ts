// core/pdf/fill: pdf.fill's items resolved to fill ops, each value read by its field's kind and format, the turn's
// one appended update with appearances drawn in the field's own font, the XFA layer spliced in step and simple
// totals recomputed, and the six effect checks before a draft moves.
export { fillPdf, type FillApplied, type PdfFillFacts } from "./apply.ts";
export { buildUpdate, type Built } from "./build.ts";
export { textBytes } from "./text-bytes.ts";
export { drawingProblem, drawnRuns, type DrawnRun } from "./decode.ts";
export { expectMatches, fieldValue, shownNow, storedOf } from "./expect.ts";
export { drawFont, fontFrom, type DrawFont } from "./fonts.ts";
export { digitsOnly, formatValue, type FormatRead } from "./formats.ts";
export { forbiddenFor, planFill, type ComputedWrite, type FillContext, type FillPlan } from "./plan.ts";
export { resolveFill, type Resolved } from "./resolve.ts";
export {
  isEmpty,
  sameStored,
  storedText,
  type FieldWrite,
  type FillBase,
  type FillCall,
  type FillOp,
  type FillRefused,
  type FillStep,
  type Stored,
} from "./types.ts";
export { lacking } from "./lend.ts";
export { drawnLetters } from "./letters.ts";
export { hundredfold, marksOf, printedDigits } from "./numbers.ts";
export { unfillable } from "./values.ts";
export { verifyPdfEffect, type PdfReaders, type Verified } from "./verify.ts";
export { datasetsValues, xfaContext, type XfaContext } from "./xfa.ts";
