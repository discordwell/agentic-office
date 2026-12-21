// A PDF tool's raw input repaired and parsed by the wire schema its arm serves: pdf-label's fill takes `label`,
// pdf-plain's find has no label query. The kernel's near-miss repair of a field's name reads the PDF tools' fields
// here.
import {
  PdfAnnotateInputSchema,
  PdfFillInputByLabelSchema,
  PdfFillInputSchema,
  PdfPagesInputSchema,
  RevertInputSchema,
  type PdfArmSwitches,
  type PdfViewSwitches,
  type WireParsed,
} from "@agentic-office/contracts";
import { KNOWN, parseInput, type FieldTable, type WireSchema } from "../kernel/input.ts";

export interface PdfSwitches {
  readonly view: PdfViewSwitches;
  readonly arm: PdfArmSwitches;
}

export const PDF_FIELDS: FieldTable = {
  ...KNOWN,
  "pdf.read": { "": ["doc", "part", "pages", "from"] },
  "pdf.find": {
    "": ["doc", "pages", "limit", "query"],
    query: ["text", "anyText", "label", "value", "empty", "note", "hidden", "matchCase"],
  },
  "pdf.render": { "": ["doc", "pages", "marks", "fields", "width"] },
  "pdf.fill": {
    "": ["doc", "base", "fields", "note"],
    "fields[]": ["field", "label", "value", "expect"],
  },
  "pdf.annotate": {
    "": ["doc", "base", "items", "note"],
    "items[]": ["note", "field", "at", "change", "remove", "expect"],
  },
  "pdf.pages": { "": ["doc", "base", "pages", "note"], "pages[]": ["page", "file", "turn"] },
};

function writeSchema(tool: string, s: PdfSwitches): WireSchema<unknown> {
  if (tool === "doc.revert") return RevertInputSchema;
  if (tool === "pdf.annotate") return PdfAnnotateInputSchema;
  if (tool === "pdf.pages") return PdfPagesInputSchema;
  if (tool === "pdf.fill")
    return s.arm.targets === "anchor_or_label" ? PdfFillInputByLabelSchema : PdfFillInputSchema;
  throw new TypeError(`${tool} is not a PDF write tool`);
}

export async function pdfWire(
  tool: string,
  raw: unknown,
  switches: () => Promise<PdfSwitches>,
): Promise<WireParsed<"pdf">> {
  const parsed = parseInput(tool, writeSchema(tool, await switches()), raw, PDF_FIELDS);
  if (!parsed.ok) return parsed;
  return {
    ok: true,
    value: parsed.value as Readonly<Record<string, unknown>>,
    notes: parsed.notes,
  };
}
