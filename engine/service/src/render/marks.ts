// What a converted PDF carries, read from its bytes: that it is a PDF, that it is tagged, and the PDF/A or PDF/UA
// part its XMP metadata claims. LibreOffice writes the catalog and the XMP stream uncompressed (inference).
import type { PdfMark } from "./targets.ts";

const LATIN1 = new TextDecoder("latin1");

/** A PDF header at the start, and an end-of-file marker in the last kilobyte. */
export function isPdf(bytes: Uint8Array): boolean {
  if (LATIN1.decode(bytes.subarray(0, 5)) !== "%PDF-") return false;
  return LATIN1.decode(bytes.subarray(Math.max(0, bytes.length - 1024))).includes("%%EOF");
}

/** An XMP property's value, as an element (<x:p>v</x:p>) or an attribute (x:p="v"). */
function xmpValue(text: string, property: string): string | null {
  const match = new RegExp(`${property}(?:>\\s*([^<\\s]+)\\s*<|="([^"]*)")`).exec(text);
  return match === null ? null : (match[1] ?? match[2] ?? null);
}

const tagged = (text: string): boolean =>
  /\/StructTreeRoot\b/.test(text) && /\/MarkInfo\s*<<[^>]*\/Marked\s+true/.test(text);

/** True when the PDF carries the mark its target asked for. */
export function carries(pdf: Uint8Array, mark: PdfMark): boolean {
  if (mark === "pdf") return true;
  const text = LATIN1.decode(pdf);
  if (mark === "tagged") return tagged(text);
  if (mark === "pdf_ua1") return tagged(text) && xmpValue(text, "pdfuaid:part") === "1";
  return (
    xmpValue(text, "pdfaid:part") === "2" &&
    xmpValue(text, "pdfaid:conformance")?.toUpperCase() === "B"
  );
}
