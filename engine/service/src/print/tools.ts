// What a drawing is made and read with: LibreOffice behind the host's converter, PDFium to read the words of what it
// drew, and the time left, as one drawing may take more than one conversion.
import type { PdfEngine } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";

export interface DrawTools {
  readonly converter: OfficeConverter;
  readonly engine: PdfEngine;
  /** Whole milliseconds left, never below 0. */
  left(): number;
}

export function drawTools(converter: OfficeConverter, engine: PdfEngine, deadlineMs: number): DrawTools {
  const end = performance.now() + deadlineMs;
  return { converter, engine, left: () => Math.max(0, Math.floor(end - performance.now())) };
}
