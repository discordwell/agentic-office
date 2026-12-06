// The coverage table: for every construct, what the projection shows, and the refusal an edit that would change it
// gets. The projection never shows a construct at another level.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { RefusalCode } from "./codes.ts";

export type CoverageLevel = "text" | "atom" | "read_only" | "opaque_unit" | "counted_only";

export const CONSTRUCT_IDS = [
  // text: shown as text and editable. 18 constructs
  "paragraph.plain",
  "paragraph.heading",
  "run.format.basic",
  "run.format.mixed",
  "chars.lookalike",
  "chars.complex",
  "run.split",
  "tab",
  "break.line",
  "list.numbered",
  "list.styled",
  "list.nested_restart",
  "table.simple",
  "table.merged",
  "table.nested",
  "hyperlink",
  "revision.near_other",
  "note.body",
  // atom: one ⟦…⟧ token inside a block's text, kept in place. 8 constructs
  "note.reference",
  "field.simple",
  "field.complex",
  "drawing.inline",
  "run.hidden",
  "break.page",
  "control.inline",
  "symbol",
  "header_footer",
  // read_only: shown, never editable. 5 constructs
  "comment.thread",
  "revision.ins_other",
  "revision.del_other",
  "revision.move",
  "section.break",
  // opaque_unit: one line. 3 constructs
  "control.block",
  "drawing.floating",
  "textbox",
  // counted_only: a count in the outline. 3 constructs
  "bookmark",
  "revision.format",
  "custom_xml",
] as const;
export type ConstructId = (typeof CONSTRUCT_IDS)[number];
export const ConstructIdSchema: Schema<ConstructId> = z.enum(CONSTRUCT_IDS);

export interface CoverageRow {
  readonly construct: ConstructId;
  readonly level: CoverageLevel;
  /** The refusal an edit gets when it would change this construct. Null: edits are allowed. */
  readonly refusal: RefusalCode | null;
  readonly note: string;
}

const text = (construct: ConstructId, note: string): CoverageRow => ({
  construct,
  level: "text",
  refusal: null,
  note,
});
const atom = (construct: ConstructId, note: string): CoverageRow => ({
  construct,
  level: "atom",
  refusal: "would_drop_atom",
  note,
});

/** 38 rows, one per ConstructId, in the order of CONSTRUCT_IDS. */
export const COVERAGE: readonly CoverageRow[] = [
  text("paragraph.plain", "A body paragraph."),
  text(
    "paragraph.heading",
    "A heading. Its number, when computed, is in the metadata, never in the text.",
  ),
  text(
    "run.format.basic",
    "Bold, italic, underline, strike, super- and subscript, shown as marks.",
  ),
  text(
    "run.format.mixed",
    "A block whose runs differ in other ways is flagged mixed_formatting. Unchanged words keep their runs.",
  ),
  text(
    "chars.lookalike",
    "Curly quotes, dash kinds, space kinds and invisibles are shown as stored and folded when matched.",
  ),
  text("chars.complex", "Scripts outside Latin and combining marks, shown as stored."),
  text("run.split", "Text split across runs reads as one string."),
  text("tab", "Shown as ⇥, and may be sent back."),
  text("break.line", "Shown as ↵, and may be sent back."),
  text("list.numbered", "Its label is in the metadata as computed, or 'label not computed'."),
  text("list.styled", "Numbering that comes from the paragraph style reads as numbered."),
  text("list.nested_restart", "Nested levels and restarted numbering, labels computed per level."),
  text(
    "table.simple",
    "A table line, one line per row, each cell's paragraphs editable; with grid, each cell's anchor. Rows and columns are inserted and deleted as tracked changes.",
  ),
  text(
    "table.merged",
    "Merged cells are flagged in_merged_cell, and the grid names spans and the cell a merge continues. Rows and columns keep merges whole.",
  ),
  text(
    "table.nested",
    "A table inside a cell is a table under that cell, with its own rows, columns and cell anchors.",
  ),
  text(
    "hyperlink",
    "Link text is editable. The target is shown and kept. set_link links words, retargets or unlinks them, and a new block or note carries links.",
  ),
  text(
    "revision.near_other",
    "A block that holds another author's pending change stays editable outside that change's span.",
  ),
  text(
    "note.body",
    "Footnote and endnote bodies, read with scope fn or en and edited there. A note's number stays first in it.",
  ),
  atom(
    "note.reference",
    "⟦fn 2⟧ or ⟦en 1⟧. The note's body is read and edited with scope fn or en. insert_note writes a new one after the words.",
  ),
  atom(
    "field.simple",
    '⟦field PAGE: "4"⟧, with its code and last result. doc.fill refuses a simple MERGEFIELD.',
  ),
  atom(
    "field.complex",
    "A field built from begin, separate and end markers, shown as one atom. doc.fill fills a MERGEFIELD by its name.",
  ),
  atom("drawing.inline", '⟦picture "name"⟧ with whether alt text is present.'),
  atom("run.hidden", '⟦hidden text: "…"⟧. Hidden text is printed and labelled hidden.'),
  atom("break.page", "⟦page break⟧"),
  {
    construct: "control.inline",
    level: "atom",
    refusal: "would_drop_atom",
    note: '⟦control "…"⟧. doc.edit keeps its words one atom; doc.fill fills it by its tag, and set_control wraps or unwraps words. A check box is ⟦check box ☐⟧ or ☒, its state; set_check ticks it, a form field\'s box too.',
  },
  atom("symbol", "⟦symbol F0E0 Wingdings⟧"),
  text(
    "header_footer",
    "Read with scope hdr1 or ftr1, with the sections and pages each shows on, and edited like the body. " +
      "protected_part: one that holds only a picture or a drawing, every one of a document that restricts editing, " +
      "and those a policy protects.",
  ),
  {
    construct: "comment.thread",
    level: "read_only",
    refusal: "read_only_scope",
    note:
      "Listed under its block after ↳, and read with scope cmt. Its text is not edited; doc.comment adds, " +
      "replies to and resolves comments.",
  },
  {
    construct: "revision.ins_other",
    level: "read_only",
    refusal: "overlaps_foreign_revision",
    note: "Another author's pending insertion, listed under its block.",
  },
  {
    construct: "revision.del_other",
    level: "read_only",
    refusal: "overlaps_foreign_revision",
    note: "Another author's pending deletion, listed under its block.",
  },
  {
    construct: "revision.move",
    level: "read_only",
    refusal: "unsafe_revision_shape",
    note: "A pending move. An edit that crosses it is refused.",
  },
  {
    construct: "section.break",
    level: "read_only",
    refusal: "protected_part",
    note: "A section mark line. Section properties are protected.",
  },
  {
    construct: "control.block",
    level: "opaque_unit",
    refusal: "opaque_target",
    note: "One line. Its text is not searched. doc.fill fills it by its tag with blocks.",
  },
  {
    construct: "drawing.floating",
    level: "opaque_unit",
    refusal: "opaque_target",
    note: "One line with its name and alt text state. Not searched.",
  },
  {
    construct: "textbox",
    level: "opaque_unit",
    refusal: "opaque_target",
    note: "One line. Its text is not searched.",
  },
  {
    construct: "bookmark",
    level: "counted_only",
    refusal: null,
    note: "Counted in the outline and kept in place. Never makes its container opaque.",
  },
  {
    construct: "revision.format",
    level: "counted_only",
    refusal: null,
    note: "A pending formatting change, counted and kept.",
  },
  {
    construct: "custom_xml",
    level: "counted_only",
    refusal: null,
    note: "Custom XML markup, counted and kept.",
  },
];
