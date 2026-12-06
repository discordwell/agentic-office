// The shared tools whose result is the named file's own: doc.revert, doc.check and doc.outline. In a session of
// several formats each serves the union of its held formats' outputs, since the tool host checks every output against
// the served manifest, and one format's schema alone made the other formats' results host faults.
import { z } from "zod";
import type { ToolManifest } from "@agentic-office/tools";
import type { DocFormat } from "../core-effect.ts";
import { docCheck } from "./check.ts";
import { DECK_CHECK, DECK_REVERT, deckRead } from "./deck-tools.ts";
import { docOutline } from "./outline.ts";
import { docRevert } from "./revert.ts";
import { PDF_CHECK, PDF_REVERT, pdfRead } from "./pdf-tools.ts";
import { sheetRead, WORKBOOK_CHECK, WORKBOOK_REVERT } from "./sheet-tools.ts";

const BY_FORMAT: Readonly<Record<string, Partial<Record<DocFormat, ToolManifest>>>> = {
  "doc.revert": { docx: docRevert, xlsx: WORKBOOK_REVERT, pptx: DECK_REVERT, pdf: PDF_REVERT },
  "doc.check": { docx: docCheck, xlsx: WORKBOOK_CHECK, pptx: DECK_CHECK, pdf: PDF_CHECK },
  "doc.outline": { docx: docOutline, xlsx: sheetRead, pptx: deckRead, pdf: pdfRead },
};

/** `m` serving each held format's output, when it is one of those tools and the session holds several formats. */
export function heldOutputs(m: ToolManifest, formats: readonly DocFormat[]): ToolManifest {
  const outputs = formats.flatMap((f) => {
    const own = BY_FORMAT[m.name]?.[f];
    return own === undefined ? [] : [own.output];
  });
  const [one, ...rest] = outputs;
  return one === undefined || rest.length === 0 ? m : { ...m, output: z.union([one, ...rest]) };
}
