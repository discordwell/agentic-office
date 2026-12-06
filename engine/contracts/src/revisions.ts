// The revision registry's vocabulary (the core/revisions row): every kind of pending revision, the shapes the core
// refuses to touch, and one registry row.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, RevisionKey, StoryScope } from "@agentic-office/types";
import { AnchorIdSchema, RevisionKeySchema, StoryScopeSchema } from "./schemas.ts";

/**
 * A revision shape the core will not edit around or decide. duplicate_id: one w:id on two live revisions.
 * move_unpaired: a move half without its other half or its range. misplaced_revision: a revision element where
 * ECMA-376 17.13.5 places none. custom_xml_move_range: a custom XML move range, which names no move the core can
 * resolve.
 */
export type RevisionShape =
  | "span_crosses_foreign_deletion"
  | "span_crosses_move"
  | "nested_too_deep"
  | "malformed_markup"
  | "revision_without_author"
  | "duplicate_id"
  | "move_unpaired"
  | "misplaced_revision"
  | "custom_xml_move_range";
export const REVISION_SHAPES: readonly RevisionShape[] = [
  "span_crosses_foreign_deletion",
  "span_crosses_move",
  "nested_too_deep",
  "malformed_markup",
  "revision_without_author",
  "duplicate_id",
  "move_unpaired",
  "misplaced_revision",
  "custom_xml_move_range",
];
/** "format" is a run's property change. A row, cell, table, section or numbering revision has its own kind. */
export type RevisionKind =
  | "insertion"
  | "deletion"
  | "para_mark_insertion"
  | "para_mark_deletion"
  | "move"
  | "format"
  | "paragraph_format"
  | "numbering"
  | "row_insertion"
  | "row_deletion"
  | "cell_insertion"
  | "cell_deletion"
  | "cell_merge"
  | "table_format"
  | "row_format"
  | "cell_format"
  | "grid_format"
  | "section_format";
export const REVISION_KINDS: readonly RevisionKind[] = [
  "insertion",
  "deletion",
  "para_mark_insertion",
  "para_mark_deletion",
  "move",
  "format",
  "paragraph_format",
  "numbering",
  "row_insertion",
  "row_deletion",
  "cell_insertion",
  "cell_deletion",
  "cell_merge",
  "table_format",
  "row_format",
  "cell_format",
  "grid_format",
  "section_format",
];
/**
 * One row of the revision registry: every pending revision of every story. The key is unique in the document and
 * names the same revision in every version the core writes from it. A move is one entry for both halves.
 */
export interface RevisionEntry {
  readonly key: RevisionKey;
  readonly kind: RevisionKind;
  /** "" where the element carries none: w:tblGridChange has no author by schema. */
  readonly author: string;
  readonly date: string;
  readonly story: StoryScope;
  /** The block that shows it, or null where no block does: the body's last section properties. */
  readonly anchor: AnchorId | null;
  /** The revision it nests in: another author's insertion that holds this deletion. */
  readonly within: RevisionKey | null;
  /** What it inserts or removes, as match text; "" for a property change. */
  readonly text: string;
  /** The other elements that are this revision: a move's other half and further pieces of either half. */
  readonly also: readonly RevisionKey[];
  /** A shape no decision may touch, or null. */
  readonly shape: RevisionShape | null;
}
export const RevisionShapeSchema: Schema<RevisionShape> = z.enum(REVISION_SHAPES);
export const RevisionKindSchema: Schema<RevisionKind> = z.enum(REVISION_KINDS);
export const RevisionEntrySchema: Schema<RevisionEntry> = z.strictObject({
  key: RevisionKeySchema,
  kind: RevisionKindSchema,
  author: z.string(),
  date: z.string(),
  story: StoryScopeSchema,
  anchor: z.nullable(AnchorIdSchema),
  within: z.nullable(RevisionKeySchema),
  text: z.string(),
  also: z.array(RevisionKeySchema),
  shape: z.nullable(RevisionShapeSchema),
});
