// The deck coverage table, as COVERAGE is for Word and SHEET_COVERAGE for a workbook: one row per construct, what the
// view shows, and the refusal a write that would change it gets. A construct is added only with its row and its
// refusal code.
import type { RefusalCode } from "../codes.ts";
import type { KeptDeckKind } from "./model-values.ts";

export type DeckCoverageLevel =
  | "shown_editable"
  | "shown_read_only"
  | "listed_kept"
  | "counted_only";
export interface DeckCoverageRow {
  readonly construct: string;
  readonly level: DeckCoverageLevel;
  readonly refusal: RefusalCode;
  readonly note: string;
}

const row = (
  construct: string,
  level: DeckCoverageLevel,
  refusal: RefusalCode,
  note: string,
): DeckCoverageRow => ({ construct, level, refusal, note });

/** What a write does with each part the reader does not model: copied as raw bytes, or deep-copied with a slide. */
const KEPT_NOTES: { readonly [K in KeptDeckKind]: string } = {
  chart:
    "Moves, resizes and deletes with its frame; deep-copied with a duplicate; its words change with doc.edit, its data with deck.chart",
  chart_workbook:
    "The chart's embedded workbook, deep-copied with its chart; written through the workbook core with its chart's words and points",
  chart_style: "A chart's style and colour parts, deep-copied with their chart",
  smartart:
    "Data, drawing, layout, style and colour parts, copied together; their text is not edited",
  media: "Video and audio kept as bytes, shared by a duplicate",
  image: "Kept as bytes; replaced only by deck.picture, removed when nothing uses it",
  ole: "Embedded objects kept as bytes, copied with a duplicate",
  ink: "Kept as bytes",
  comments: "Modern comments kept; not copied with a duplicate, which the receipt says",
  comment_authors: "Kept as bytes",
  tags: "Kept as bytes, copied with a duplicate",
  vba: "vbaProject.bin kept as raw bytes and never run",
  embedded_font: "Embedded OpenType kept as bytes; its text is measured with the class fallback",
  custom_xml: "Kept as bytes",
  handout_master: "Kept as bytes",
  notes_master: "Kept; a new notes slide takes its placeholders",
  pres_props: "Kept as bytes",
  view_props: "Kept as bytes",
  table_styles: "Kept; a table's cell text reads its band styles",
  thumbnail: "Kept as bytes",
  doc_props:
    "docProps/app.xml's slide counts and titles follow slide ops; nothing else there changes",
  other: "Kept as raw bytes",
};
const KEPT_DECK_KINDS = Object.keys(KEPT_NOTES) as KeptDeckKind[];

export const DECK_COVERAGE: readonly DeckCoverageRow[] = [
  row(
    "placeholder.text",
    "shown_editable",
    "wrong_unit",
    "Title, subtitle and content text, by paragraph",
  ),
  row("text_box.text", "shown_editable", "wrong_unit", "A free text box's paragraphs"),
  row("shape.text", "shown_editable", "wrong_unit", "Text in a preset or custom shape"),
  row("group.member", "shown_editable", "group_member", "A member moves only with member: true"),
  row(
    "table.cell_text",
    "shown_editable",
    "unsupported_in_v1",
    "Rows and columns are added and deleted with deck.table; one through merged cells is refused",
  ),
  row(
    "notes.text",
    "shown_editable",
    "expected_text_mismatch",
    "Added to a slide that has none, with a notes master where the deck has none",
  ),
  row(
    "piece.place",
    "shown_editable",
    "would_leave_slide",
    "Every piece's box, after inheritance and group transforms",
  ),
  row(
    "picture",
    "shown_editable",
    "image_unreadable",
    "Replaced in its frame, alt text changed, drawn again at its own aspect, added; a stretched one is flagged",
  ),
  row(
    "slide",
    "shown_editable",
    "last_slide",
    "Added, duplicated, moved, deleted, hidden and relaid out",
  ),
  row(
    "section.membership",
    "shown_editable",
    "invalid_input",
    "Sections started, moved, renamed and deleted with deck.slides; an emptied one is named",
  ),
  row(
    "theme.slot",
    "shown_editable",
    "expected_text_mismatch",
    "Colour slots and the heading and body faces",
  ),
  row(
    "chart",
    "shown_editable",
    "chart_not_editable",
    "Its categories, series and points from its caches, and whether its workbook holds them; its words change with doc.edit, its data with deck.chart",
  ),
  row("smartart", "shown_read_only", "read_only_piece", "Its box moves; its text is read only"),
  row("media", "shown_read_only", "read_only_piece", "Its box moves; its bytes are kept"),
  row("ole", "shown_read_only", "read_only_piece", "Its box moves; its bytes are kept"),
  row("ink", "shown_read_only", "read_only_piece", "Its box moves; its bytes are kept"),
  row(
    "other",
    "shown_read_only",
    "read_only_piece",
    "A graphic frame of a kind the reader does not model: its box moves; its bytes are kept",
  ),
  row("run.math", "shown_read_only", "would_drop_atom", "Printed ⟦math⟧; an edit must keep it"),
  row(
    "run.field",
    "shown_read_only",
    "would_drop_atom",
    "Printed as ⟦slide number⟧ and the like, never its cached text",
  ),
  row(
    "text.warped",
    "shown_read_only",
    "unsupported_in_v1",
    "WordArt-warped text: its fit is not computed",
  ),
  row(
    "text.vertical",
    "shown_read_only",
    "unsupported_in_v1",
    "Vertical text: its fit is not computed",
  ),
  row(
    "alternate_content",
    "shown_read_only",
    "read_only_piece",
    "Pieces inside mc:AlternateContent are read only",
  ),
  row(
    "master_shape",
    "shown_read_only",
    "read_only_piece",
    "Shapes of a master or layout, drawn on its slides",
  ),
  ...KEPT_DECK_KINDS.map((k) => row(`kept.${k}`, "listed_kept", "read_only_piece", KEPT_NOTES[k])),
  row(
    "comment.thread",
    "counted_only",
    "would_break_links",
    "Counted; a delete that would orphan one is refused",
  ),
  row("tag", "counted_only", "unsupported_in_v1", "Counted; kept as bytes"),
];
