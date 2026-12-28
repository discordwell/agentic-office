// The projection's shape. The text the model reads is rendered from it by one function (./view).
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type {
  ToolActor,
  AnchorId,
  AnyTarget,
  ChangeMode,
  DraftRev,
  FileId,
  StoryScope,
  VersionId,
} from "@agentic-office/types";
import { ConstructIdSchema, type ConstructId } from "./coverage.ts";
import {
  AnchorIdSchema,
  AnyTargetSchema,
  ChangeModeSchema,
  DraftRevSchema,
  FileIdSchema,
  StoryScopeSchema,
  opt,
  VersionIdSchema,
} from "./schemas.ts";
import {
  PendingChangeSchema,
  ProjectedCommentSchema,
  type PendingChange,
  type ProjectedComment,
} from "./pending.ts";
import { StoryPlaceSchema, type StoryPlace } from "./placement.ts";
import { ReadInputSchema, type ReadInput } from "./tools/inputs.ts";

export interface Projection {
  readonly header: ProjectionHeader;
  readonly blocks: readonly ProjectedBlock[];
  readonly footer: ProjectionFooter;
  /** The read asked for tables as grids: each row line names its cells by anchor and grid columns. */
  readonly grid?: boolean;
  /** A window that starts inside a table: that table and its header rows, printed first. */
  readonly context?: readonly ProjectedBlock[];
  /** A window of a header or footer: its sections and pages. */
  readonly shows?: readonly StoryPlace[];
}
export interface ProjectionHeader {
  /** The file name. */
  readonly doc: string;
  readonly file: FileId;
  readonly draft: DraftRev;
  readonly mode: ChangeMode;
  readonly editAuthor: string;
  /** On every read path and every receipt. */
  readonly changedSinceBase: readonly PersonChangeNote[];
}
/** first, last and total count blocks by ordinal. */
interface FooterCounts {
  readonly first: number;
  readonly last: number;
  readonly total: number;
}
export type ProjectionFooter =
  | (FooterCounts & { readonly complete: true })
  | (FooterCounts & { readonly complete: false; readonly next: ReadInput });
export interface PersonChangeNote {
  readonly actor: ToolActor;
  readonly version: VersionId;
  readonly blocks: readonly {
    readonly anchor: AnyTarget;
    readonly change: "text" | "inserted" | "deleted";
    readonly now: string | null;
  }[];
}
/**
 * Paragraphs inside a table cell are TextBlocks with `inCell` set. They follow their row in `blocks`, share its
 * ordinal, and render on the row's line, so a window and the outline count a row as one block. A read's window holds
 * no CellBlock: each row's `grid` names its cells. A CellBlock is what a cell's own anchor names.
 */
export type ProjectedBlock =
  | TextBlock
  | TableBlock
  | RowBlock
  | CellBlock
  | OpaqueBlock
  | SectionMark;
export interface BlockBase {
  readonly anchor: AnchorId;
  readonly scope: StoryScope;
  /** Position in the story, from 1. */
  readonly ordinal: number;
  readonly place: Place;
  readonly editable: Editability;
}
/** "2. How to appeal", block 3. The heading itself is block 1 under its own heading. */
export interface Place {
  readonly under: string | null;
  readonly nth: number;
}
export interface TextBlock extends BlockBase {
  readonly kind: "heading" | "paragraph" | "list_item";
  /** The match text: the accepted view, as stored, with ⇥, ↵ and ⟦…⟧ atoms. */
  readonly text: string;
  readonly inline: readonly InlineToken[];
  /** The mark of the note it is the first paragraph of, "⟦fn 2⟧", where its text does not hold it. */
  readonly opens?: string;
  /** The marks its paragraph style gives. Set when the line shows marks (DocArmSwitches.lineMarks). */
  readonly styleMarks?: readonly Mark[];
  /** The style's display name. For a paragraph in a cell, its table's style: search prints it "[Table Grid cell]". */
  readonly style: string;
  readonly headingLevel: number | null;
  /** label null: not computed. */
  readonly list: {
    readonly listId: number;
    readonly level: number;
    readonly label: string | null;
  } | null;
  readonly inCell: {
    readonly table: AnchorId;
    readonly row: number;
    readonly column: number;
  } | null;
  readonly facts: readonly BlockFact[];
  /** Other authors' and your own pending revisions in this block. */
  readonly pending: readonly PendingChange[];
  readonly comments: readonly ProjectedComment[];
}
export interface TableBlock extends BlockBase {
  readonly kind: "table";
  readonly rows: number;
  readonly columns: number;
  readonly headerRow: boolean;
  readonly merged: boolean;
  readonly style: string;
  /** The changes of its own look, where the folder lists them under its line. */
  readonly pending?: readonly PendingChange[];
}
/** cells: each cell's paragraph anchors, in column order; grid: each cell's own anchor and place on the grid; pending:
 * its own insertion or format change, and each row the accepted view leaves out just before it, as its row_deletion
 * then the changes it holds; after: on its table's last row shown, the rows left out after it. */
export interface RowBlock extends BlockBase {
  readonly kind: "row";
  readonly table: AnchorId;
  readonly cells: readonly (readonly AnchorId[])[];
  readonly grid: readonly GridCell[];
  readonly header: boolean;
  readonly pending: readonly PendingChange[];
  readonly after?: readonly PendingChange[];
}
/** One cell of a row on its table's grid. */
export interface GridCell {
  readonly anchor: AnchorId;
  /** The first grid column the cell covers, from 1. */
  readonly column: number;
  /** How many grid columns it covers. */
  readonly span: number;
  /** The cell above whose vertical merge this one continues, or null. A continuing cell shows no text of its own. */
  readonly continues: AnchorId | null;
  /** The cell's pending insertion, deletion or merge change, or null. */
  readonly pending: PendingChange | null;
}
/** A cell, as its own anchor names it: where a column is inserted or deleted. */
export interface CellBlock extends BlockBase {
  readonly kind: "cell";
  readonly table: AnchorId;
  readonly row: AnchorId;
  readonly column: number;
  readonly span: number;
  readonly continues: AnchorId | null;
  readonly pending: PendingChange | null;
}
export interface OpaqueBlock extends BlockBase {
  readonly kind: "opaque";
  readonly construct: ConstructId;
  readonly description: string;
  readonly altText: "present" | "absent" | "n/a";
  /** The alt text of a floating picture that has one. */
  readonly alt?: string;
  /** A text box's words, a paragraph each, in reading order, each link as [words](address). */
  readonly words?: readonly string[];
  /** Which of a text box's words, from 0, a save can change by its line: those of paragraphs of text and links alone. */
  readonly plain?: readonly number[];
  /** The changes pending inside it, where the folder lists them under its line. */
  readonly pending?: readonly PendingChange[];
  /** The comments on it, where it stands in a paragraph without words, and those inside a block content control. */
  readonly comments?: readonly ProjectedComment[];
}
export interface SectionMark extends BlockBase {
  readonly kind: "section_mark";
  readonly facts: string;
  /** The changes of its section's setup and of the break itself, where the folder lists them under its line. */
  readonly pending?: readonly PendingChange[];
}
export type Editability =
  | { readonly edit: true }
  | {
      readonly edit: false;
      readonly why: "protected_part" | "read_only_scope" | "opaque" | "structural";
    };
export type BlockFact =
  | "hidden_text"
  | "mixed_formatting"
  | "other_formatting"
  | "all_hidden"
  | "in_merged_cell";
export type Mark = "b" | "i" | "u" | "s" | "sup" | "sub";
/**
 * The face a run's own properties give its text where it differs from its styles': a typeface, a size in points, a
 * colour as upper-case hex or "auto", a highlight as Word names it, the language its Latin text is checked in as a
 * language tag. Only the folder asks for it.
 */
export interface RunLook {
  /** The typeface of all its letters, but those of a script one of the next three names another for. */
  readonly font?: string;
  /** The typeface of its Latin letters, figures and signs, of its East Asian letters, and of its complex scripts'. */
  readonly latin?: string;
  readonly eastAsia?: string;
  readonly complex?: string;
  readonly size?: number;
  readonly color?: string;
  readonly highlight?: string;
  readonly lang?: string;
}
export type InlineToken =
  | {
      readonly t: "text";
      readonly text: string;
      readonly marks: readonly Mark[];
      readonly look?: RunLook;
      /** A folder's line wrote its first number as signs, "2\. Deliveries": words, and no item's number. */
      readonly signs?: true;
    }
  /** Rendered as ⇥, with its run's own face and its underline as ["u"]. */
  | { readonly t: "tab"; readonly look?: RunLook; readonly marks?: readonly Mark[] }
  /** Rendered as ↵. */
  | { readonly t: "line_break" }
  | { readonly t: "link"; readonly target: string; readonly children: readonly InlineToken[] }
  /**
   * token is the whole "⟦fn 2⟧" text. look: a field's face where faces show, as its result's runs draw it, or as its
   * line writes it.
   */
  | {
      readonly t: "atom";
      readonly atom: AtomKind;
      readonly token: string;
      readonly look?: RunLook;
    };
export type AtomKind =
  | "note_ref"
  | "field"
  | "picture"
  | "hidden"
  | "page_break"
  | "control"
  | "symbol";
export const PersonChangeNoteSchema: Schema<PersonChangeNote> = z.strictObject({
  actor: ToolActorSchema,
  version: VersionIdSchema,
  blocks: z.array(
    z.strictObject({
      anchor: AnyTargetSchema,
      change: z.enum(["text", "inserted", "deleted"]),
      now: z.string().nullable(),
    }),
  ),
});
export const ProjectionHeaderSchema: Schema<ProjectionHeader> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  draft: DraftRevSchema,
  mode: ChangeModeSchema,
  editAuthor: z.string(),
  changedSinceBase: z.array(PersonChangeNoteSchema),
});
const count = z.number().int().min(0);
export const ProjectionFooterSchema: Schema<ProjectionFooter> = z.union([
  z.strictObject({ complete: z.literal(true), first: count, last: count, total: count }),
  z.strictObject({
    complete: z.literal(false),
    first: count,
    last: count,
    total: count,
    next: ReadInputSchema,
  }),
]);
export const PlaceSchema: Schema<Place> = z.strictObject({
  under: z.string().nullable(),
  nth: z.number().int().min(1),
});
export const EditabilitySchema: Schema<Editability> = z.union([
  z.strictObject({ edit: z.literal(true) }),
  z.strictObject({
    edit: z.literal(false),
    why: z.enum(["protected_part", "read_only_scope", "opaque", "structural"]),
  }),
]);
export const BlockFactSchema: Schema<BlockFact> = z.enum([
  "hidden_text",
  "mixed_formatting",
  "other_formatting",
  "all_hidden",
  "in_merged_cell",
]);
export const MarkSchema: Schema<Mark> = z.enum(["b", "i", "u", "s", "sup", "sub"]);
const TabMarks = z.array(MarkSchema);
export const AtomKindSchema: Schema<AtomKind> = z.enum([
  "note_ref",
  "field",
  "picture",
  "hidden",
  "page_break",
  "control",
  "symbol",
]);
export const RunLookSchema: Schema<RunLook> = z.strictObject({
  font: opt(z.string().min(1)),
  latin: opt(z.string().min(1)),
  eastAsia: opt(z.string().min(1)),
  complex: opt(z.string().min(1)),
  size: opt(z.number().positive()),
  color: opt(z.string().min(1)),
  highlight: opt(z.string().min(1)),
  lang: opt(z.string().min(1)),
});
export const InlineTokenSchema: Schema<InlineToken> = z.lazy(() =>
  z.union([
    z.strictObject({
      t: z.literal("text"),
      text: z.string(),
      marks: z.array(MarkSchema),
      look: opt(RunLookSchema),
    }),
    z.strictObject({ t: z.literal("tab"), look: opt(RunLookSchema), marks: opt(TabMarks) }),
    z.strictObject({ t: z.literal("line_break") }),
    z.strictObject({
      t: z.literal("link"),
      target: z.string(),
      children: z.array(InlineTokenSchema),
    }),
    z.strictObject({
      t: z.literal("atom"),
      atom: AtomKindSchema,
      token: z.string(),
      look: opt(RunLookSchema),
    }),
  ]),
);
const blockBase = {
  anchor: AnchorIdSchema,
  scope: StoryScopeSchema,
  ordinal: z.number().int().min(1),
  place: PlaceSchema,
  editable: EditabilitySchema,
};
export const TextBlockSchema: Schema<TextBlock> = z.strictObject({
  ...blockBase,
  kind: z.enum(["heading", "paragraph", "list_item"]),
  text: z.string(),
  inline: z.array(InlineTokenSchema),
  styleMarks: opt(z.array(MarkSchema)),
  style: z.string(),
  headingLevel: z.number().int().min(1).nullable(),
  list: z
    .strictObject({
      listId: z.number().int(),
      level: z.number().int().min(0),
      label: z.string().nullable(),
    })
    .nullable(),
  inCell: z
    .strictObject({
      table: AnchorIdSchema,
      row: z.number().int().min(1),
      column: z.number().int().min(1),
    })
    .nullable(),
  facts: z.array(BlockFactSchema),
  pending: z.array(PendingChangeSchema),
  comments: z.array(ProjectedCommentSchema),
});
export const TableBlockSchema: Schema<TableBlock> = z.strictObject({
  ...blockBase,
  kind: z.literal("table"),
  rows: count,
  columns: count,
  headerRow: z.boolean(),
  merged: z.boolean(),
  style: z.string(),
  pending: opt(z.array(PendingChangeSchema)),
});
const gridCell = {
  column: z.number().int().min(1),
  span: z.number().int().min(1),
  continues: z.nullable(AnchorIdSchema),
  pending: z.nullable(PendingChangeSchema),
};
export const GridCellSchema: Schema<GridCell> = z.strictObject({
  anchor: AnchorIdSchema,
  ...gridCell,
});
export const RowBlockSchema: Schema<RowBlock> = z.strictObject({
  ...blockBase,
  kind: z.literal("row"),
  table: AnchorIdSchema,
  cells: z.array(z.array(AnchorIdSchema)),
  grid: z.array(GridCellSchema),
  header: z.boolean(),
  pending: z.array(PendingChangeSchema),
  after: opt(z.array(PendingChangeSchema)),
});
export const CellBlockSchema: Schema<CellBlock> = z.strictObject({
  ...blockBase,
  kind: z.literal("cell"),
  table: AnchorIdSchema,
  row: AnchorIdSchema,
  ...gridCell,
});
export const OpaqueBlockSchema: Schema<OpaqueBlock> = z.strictObject({
  ...blockBase,
  kind: z.literal("opaque"),
  construct: ConstructIdSchema,
  description: z.string(),
  altText: z.enum(["present", "absent", "n/a"]),
  alt: opt(z.string()),
  words: opt(z.array(z.string())),
  plain: opt(z.array(z.number().int().min(0))),
  pending: opt(z.array(PendingChangeSchema)),
  comments: opt(z.array(ProjectedCommentSchema)),
});
export const SectionMarkSchema: Schema<SectionMark> = z.strictObject({
  ...blockBase,
  kind: z.literal("section_mark"),
  facts: z.string(),
  pending: opt(z.array(PendingChangeSchema)),
});
export const ProjectedBlockSchema: Schema<ProjectedBlock> = z.union([
  TextBlockSchema,
  TableBlockSchema,
  RowBlockSchema,
  CellBlockSchema,
  OpaqueBlockSchema,
  SectionMarkSchema,
]);
export const ProjectionSchema: Schema<Projection> = z.strictObject({
  header: ProjectionHeaderSchema,
  blocks: z.array(ProjectedBlockSchema),
  footer: ProjectionFooterSchema,
  grid: opt(z.boolean()),
  context: opt(z.array(ProjectedBlockSchema)),
  shows: opt(z.array(StoryPlaceSchema)),
});
