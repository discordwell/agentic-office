// The conversion targets, one row each: the form a target sends and the mark its PDF must carry. The fields are
// LibreOffice's PDF export options as the converter's `options` field, filter data JSON. Filter data given replaces
// every export default, so a row that sends options names UseTaggedPDF too.
import type { ConvertTarget, RenderRefusalCode } from "@agentic-office/contracts/render";

/** What a PDF must carry for its target to count as honoured. */
export type PdfMark = "pdf" | "tagged" | "pdf_ua1" | "pdf_a2b";

export interface TargetRow {
  /** The route's last segment: the format the converter converts to. */
  readonly format: "pdf";
  /** The form's text fields, after the file. */
  readonly fields: readonly { readonly name: string; readonly value: string }[];
  readonly mark: PdfMark;
  /** The export case: 1 a plain or tagged PDF, 2 PDF/UA-1, 3 PDF/A-2b. */
  readonly r1: 1 | 2 | 3;
}

/** The form's field names, as the converter reads them. */
export const DOCUMENT_FIELD = "document";
export const OPTIONS_FIELD = "options";

/** LibreOffice PDF export options as the filter data its export reads: `{"Name":{"type","value"}}`. */
export const exportOptions = (options: Readonly<Record<string, boolean | number>>): string =>
  JSON.stringify(
    Object.fromEntries(
      Object.entries(options).map(([name, value]) => [
        name,
        typeof value === "boolean"
          ? { type: "boolean", value: String(value) }
          : { type: "long", value: String(value) },
      ]),
    ),
  );

const options = (o: Readonly<Record<string, boolean | number>>) => [
  { name: OPTIONS_FIELD, value: exportOptions(o) },
];

export const TARGETS: Readonly<Record<ConvertTarget, TargetRow>> = {
  // A plain conversion is tagged. The tagged target still asks by name, so a default that flips shows as a refusal,
  // never as an untagged PDF in a tagged target's place.
  pdf: { format: "pdf", fields: [], mark: "pdf", r1: 1 },
  pdf_tagged: { format: "pdf", fields: options({ UseTaggedPDF: true }), mark: "tagged", r1: 1 },
  // PDF/UA-1 through the export's PDFUACompliance, with tagging named too.
  pdf_ua1: {
    format: "pdf",
    fields: options({ PDFUACompliance: true, UseTaggedPDF: true }),
    mark: "pdf_ua1",
    r1: 2,
  },
  // PDF/A-2b through SelectPdfVersion 2, which tags the file as well.
  pdf_a2b: { format: "pdf", fields: options({ SelectPdfVersion: 2 }), mark: "pdf_a2b", r1: 3 },
  // A deck's pages: its hidden slides too, or a notes page a slide (the slide above its speaker notes), or both.
  pdf_hidden_slides: {
    format: "pdf",
    fields: options({ ExportHiddenSlides: true, UseTaggedPDF: true }),
    mark: "pdf",
    r1: 1,
  },
  pdf_notes_pages: {
    format: "pdf",
    fields: options({ ExportNotesPages: true, ExportOnlyNotesPages: true, UseTaggedPDF: true }),
    mark: "pdf",
    r1: 1,
  },
  pdf_notes_pages_hidden_slides: {
    format: "pdf",
    fields: options({
      ExportNotesPages: true,
      ExportOnlyNotesPages: true,
      ExportHiddenSlides: true,
      UseTaggedPDF: true,
    }),
    mark: "pdf",
    r1: 1,
  },
};

/**
 * The statuses the converter answers in place of a PDF, each with the code it means: 400 is
 * a form or options it refuses (bad options), 422 a file that does not load, 503 a converter at its cap on
 * conversions at once, 504 its own deadline passed. A status not listed is bad_answer. A deadline the transport
 * reaches first is no answer at all: its timedOut.
 */
export const REFUSED_STATUSES: ReadonlyMap<number, RenderRefusalCode> = new Map([
  [400, "unsupported_target"],
  [422, "load_failed"],
  [503, "unreachable"],
  [504, "deadline"],
]);
