// The PDF coverage table, as SHEET_COVERAGE and DECK_COVERAGE are: one row per construct, what the view shows, and the
// refusal a write that would change it gets. A construct is added only with its row and its refusal code.
import type { RefusalCode } from "../codes.ts";
import type { KeptObject } from "./model-facts.ts";

export type PdfCoverageLevel =
  | "shown_editable"
  | "shown_read_only"
  | "listed_kept"
  | "counted_only";
export interface PdfCoverageRow {
  readonly construct: string;
  readonly level: PdfCoverageLevel;
  readonly refusal: RefusalCode;
  readonly note: string;
}

const row = (
  construct: string,
  level: PdfCoverageLevel,
  refusal: RefusalCode,
  note: string,
): PdfCoverageRow => ({ construct, level, refusal, note });

const KEPT: { readonly [K in KeptObject["kind"]]: string } = {
  javascript: "Document and field scripts kept as bytes and never run; counted in the header",
  optional_content: "Layers kept; a layer that is off is a hidden fact",
  three_d: "3D annotations kept as bytes",
  rich_media: "Rich media kept as bytes",
  piece_info: "Application data kept as bytes",
  xfa_template: "The XFA template kept as bytes; only the datasets packet is spliced",
  unknown_page_key: "A page key the reader does not model, kept on its page",
};

export const PDF_COVERAGE: readonly PdfCoverageRow[] = [
  row(
    "field.text",
    "shown_editable",
    "value_format",
    "Filled with its format, MaxLen and comb rules",
  ),
  row(
    "field.checkbox",
    "shown_editable",
    "value_not_a_choice",
    "/V and every /AS; never drawn",
  ),
  row("field.radio", "shown_editable", "value_not_a_choice", "/V on the group, /AS on each kid"),
  row(
    "field.combo",
    "shown_editable",
    "value_not_a_choice",
    "One choice, or any text when editable",
  ),
  row("field.list", "shown_editable", "value_not_a_choice", "/V and /I; several when multi-select"),
  row(
    "field.signature",
    "shown_read_only",
    "read_only_field",
    "Only a person signs",
  ),
  row("field.push_button", "shown_read_only", "read_only_field", "A button holds no value"),
  row("field.read_only", "shown_read_only", "read_only_field", "The read-only flag"),
  row(
    "field.rich_text",
    "shown_read_only",
    "unsupported_in_v1",
    "rich_text_fill: needs its own writer",
  ),
  row("field.password", "shown_read_only", "read_only_field", "Shown with no value"),
  row("field.file_select", "shown_read_only", "read_only_field", "Shown with no value"),
  row(
    "field.calculated",
    "shown_read_only",
    "calculated_field",
    "Simple sums computed; scripts listed",
  ),
  row("field.locked", "shown_read_only", "field_locked", "A FieldMDP lock names it"),
  row("field.xfa_unbound", "shown_read_only", "xfa_unbound", "No XFA data node binds it"),
  row(
    "note.note",
    "shown_editable",
    "expected_text_mismatch",
    "pdf.annotate adds, changes and removes notes",
  ),
  row("note.highlight", "shown_read_only", "unsupported_in_v1", "pdf.annotate writes notes only"),
  row("note.underline", "shown_read_only", "unsupported_in_v1", "pdf.annotate writes notes only"),
  row("note.strikeout", "shown_read_only", "unsupported_in_v1", "pdf.annotate writes notes only"),
  row(
    "note.other_kind",
    "shown_read_only",
    "not_a_note",
    "Free text, ink, shapes, stamps, files, links",
  ),
  row(
    "note.other_author",
    "shown_read_only",
    "foreign_note",
    "Another author's text: a note of ours instead",
  ),
  row(
    "page",
    "shown_read_only",
    "unsupported_in_v1",
    "Not served: pdf.pages moves, rotates, inserts and deletes",
  ),
  row(
    "page.no_text",
    "shown_read_only",
    "no_text_layer",
    "A scan or a page with no text: render it",
  ),
  row(
    "bookmark",
    "shown_read_only",
    "unsupported_in_v1",
    "Not served: pdf.pages adds, renames and removes",
  ),
  row(
    "text.page",
    "shown_read_only",
    "unsupported_in_v1",
    "Not served: pdf.fix edits it, in a font that allows it",
  ),
  row("text.type3", "shown_read_only", "text_not_editable", "Type 3 glyphs are drawings"),
  row(
    "text.shared_xobject",
    "shown_read_only",
    "text_not_editable",
    "Drawn on several pages at once",
  ),
  row(
    "text.covered",
    "shown_read_only",
    "unsupported_in_v1",
    "Under a later opaque fill: printed as covered",
  ),
  ...(Object.keys(KEPT) as KeptObject["kind"][]).map((k) =>
    row(`kept.${k}`, "listed_kept", "unsupported_in_v1", KEPT[k]),
  ),
  row(
    "attachment",
    "listed_kept",
    "unsupported_in_v1",
    "Listed with its name and size; never opened",
  ),
  row("metadata.xmp", "listed_kept", "unsupported_in_v1", "Never written"),
  row(
    "named_destination",
    "counted_only",
    "links_would_break",
    "Counted; page operations keep them",
  ),
  row(
    "structure_element",
    "counted_only",
    "unsupported_in_v1",
    "Counted; tags travel with their pages",
  ),
  row("optional_content.membership", "counted_only", "unsupported_in_v1", "Counted"),
];
