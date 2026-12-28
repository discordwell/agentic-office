// The records a refusal reason is built from: the protected parts, the capabilities the tools lack, the anchor and
// revision candidates a refusal offers, an input issue, a comment a refusal lists, a fillable slot, batch_overlap, and
// the two refusals of an edit by text.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  CommentKey,
  DraftRev,
  OpId,
  RevisionKey,
  ToolActor,
} from "@agentic-office/types";
import { PlaceSchema, type Place } from "./projection.ts";
import { RevisionKindSchema, type RevisionKind } from "./revisions.ts";
import { AnchorIdSchema, CommentKeySchema, RevisionKeySchema } from "./schemas.ts";

/**
 * header and footer: a policy protects them. letterhead: a header or footer that holds only pictures or drawings.
 * restricted_editing: the document's own protection (w:documentProtection) keeps every header and footer from edits.
 * locked_control: a content control whose w:lock keeps its content from edits. next_header, next_footer and
 * next_header_footer: a deleted section break's pages would show the next section's own in place of theirs.
 * tracked_break: a break whose header or footer the next section shows, deleted with changes tracked.
 */
export type ProtectedPart =
  | "header"
  | "footer"
  | "letterhead"
  | "restricted_editing"
  | "section_properties"
  | "next_header"
  | "next_footer"
  | "next_header_footer"
  | "tracked_break"
  | "locked_control";
export type Capability =
  | "table_structure"
  | "format_change"
  | "comment_write"
  | "review_accept_reject"
  | "fill_kind"
  | "move"
  | "counted_replace"
  | "fill_block_links"
  | "dynamic_array_write"
  | "strict_write"
  | "rich_text_write"
  | "rules_write"
  | "sort"
  | "copy_sheet"
  | "kept_part_rewrite"
  | DeckCapability
  | PdfCapability;
/** What a deck refusal names; table_structure is Word's. */
export type DeckCapability =
  | "chart_data"
  | "smartart_text"
  | "add_piece"
  | "svg_image"
  | "group"
  | "cross_master_layout"
  | "master_edit"
  | "animation_write"
  | "connector_reroute"
  | "section_edit"
  | "rotated_resize"
  | "table_merge";
/** What a PDF refusal names: a write no served PDF tool does. */
export type PdfCapability =
  | "rich_text_fill"
  | "mark_colour"
  | "pdf_annotate"
  | "pdf_pages"
  | "pdf_assemble"
  | "pdf_redact"
  | "pdf_text_fix"
  | "flat_form"
  | "encrypted_pdf"
  | "sign";
export type NoChangeWhy =
  | "same_text"
  | "already_deleted"
  | "empty_batch"
  | "nothing_to_revert"
  | "nothing_to_review"
  | "already_resolved"
  | "already_open"
  | "already_formatted"
  | "already_filled"
  | "already_empty";
/** cells_per_call and sheet_size: a workbook's 5,000 cells per call and 1,048,576 rows by 16,384 columns. */
export type LimitKind =
  | "ops_per_call"
  | "ops_per_turn"
  | "regex_time"
  | "cells_per_call"
  | "sheet_size";
export interface RevisionCandidate {
  readonly key: RevisionKey;
  readonly kind: RevisionKind;
  readonly author: string;
  readonly text: string;
}
export interface AnchorCandidate {
  readonly anchor: AnchorId;
  readonly text: string;
  readonly why: "typo" | "same_text" | "contains" | "nearby" | "replaced_by";
  /** A deck's: the slide the candidate is on, by its number in the draft. */
  readonly slide?: number;
}
/** A unit of a deck call whose text does not hold its expect, which the call's one refusal names beside the first. */
export interface MismatchedExpect {
  readonly anchor: AnchorId;
  readonly expect: string;
  readonly blockText: string;
}
export interface InputIssue {
  readonly path: string;
  readonly problem: string;
  readonly expected: string;
  readonly didYouMean: string | null;
}
/** A style the document defines, as style_not_found offers it: its id and the name the projection shows. */
export interface StyleCandidate {
  readonly id: string;
  readonly name: string;
}
/** A fillable slot's kind: a content control's, a merge field, or a {{name}} tag. */
export type SlotKind =
  | "rich_text"
  | "plain_text"
  | "combo_box"
  | "drop_down"
  | "date"
  | "block"
  | "merge_field"
  | "tag";
/** A slot a template offers, as the outline lists it. `anchor`: the first block that holds it. */
export interface SlotCandidate {
  readonly name: string;
  readonly kind: SlotKind;
  readonly title: string | null;
  readonly anchor: AnchorId;
}
export interface ListedComment {
  readonly key: CommentKey;
  readonly author: string;
  readonly text: string;
}

export const ProtectedPartSchema: Schema<ProtectedPart> = z.enum([
  "header",
  "footer",
  "letterhead",
  "restricted_editing",
  "section_properties",
  "next_header",
  "next_footer",
  "next_header_footer",
  "tracked_break",
  "locked_control",
]);
export const CapabilitySchema: Schema<Capability> = z.enum([
  "table_structure",
  "format_change",
  "comment_write",
  "review_accept_reject",
  "fill_kind",
  "move",
  "counted_replace",
  "fill_block_links",
  "dynamic_array_write",
  "strict_write",
  "rich_text_write",
  "rules_write",
  "sort",
  "copy_sheet",
  "kept_part_rewrite",
  "chart_data",
  "smartart_text",
  "add_piece",
  "svg_image",
  "group",
  "cross_master_layout",
  "master_edit",
  "animation_write",
  "connector_reroute",
  "section_edit",
  "rotated_resize",
  "table_merge",
  "rich_text_fill",
  "mark_colour",
  "pdf_annotate",
  "pdf_pages",
  "pdf_assemble",
  "pdf_redact",
  "pdf_text_fix",
  "flat_form",
  "encrypted_pdf",
  "sign",
]);
export const NoChangeWhySchema: Schema<NoChangeWhy> = z.enum([
  "same_text",
  "already_deleted",
  "empty_batch",
  "nothing_to_revert",
  "nothing_to_review",
  "already_resolved",
  "already_open",
  "already_formatted",
  "already_filled",
  "already_empty",
]);
export const LimitKindSchema: Schema<LimitKind> = z.enum([
  "ops_per_call",
  "ops_per_turn",
  "regex_time",
  "cells_per_call",
  "sheet_size",
]);
export const AnchorCandidateSchema: Schema<AnchorCandidate> = z.strictObject({
  anchor: AnchorIdSchema,
  text: z.string(),
  why: z.enum(["typo", "same_text", "contains", "nearby", "replaced_by"]),
  slide: z.exactOptional(z.number().int().min(1)),
});
export const MismatchedExpectSchema: Schema<MismatchedExpect> = z.strictObject({
  anchor: AnchorIdSchema,
  expect: z.string(),
  blockText: z.string(),
});
export const RevisionCandidateSchema: Schema<RevisionCandidate> = z.strictObject({
  key: RevisionKeySchema,
  kind: RevisionKindSchema,
  author: z.string(),
  text: z.string(),
});
export const InputIssueSchema: Schema<InputIssue> = z.strictObject({
  path: z.string(),
  problem: z.string(),
  expected: z.string(),
  didYouMean: z.string().nullable(),
});
export const StyleCandidateSchema: Schema<StyleCandidate> = z.strictObject({
  id: z.string(),
  name: z.string(),
});
export const SlotKindSchema: Schema<SlotKind> = z.enum([
  "rich_text",
  "plain_text",
  "combo_box",
  "drop_down",
  "date",
  "block",
  "merge_field",
  "tag",
]);
export const SlotCandidateSchema: Schema<SlotCandidate> = z.strictObject({
  name: z.string(),
  kind: SlotKindSchema,
  title: z.string().nullable(),
  anchor: AnchorIdSchema,
});
export const ListedCommentSchema: Schema<ListedComment> = z.strictObject({
  key: CommentKeySchema,
  author: z.string(),
  text: z.string(),
});

/** Two items of one batch that write one span, or a block one deletes and another writes. */
export interface BatchOverlap {
  readonly code: "batch_overlap";
  readonly first: number;
  readonly second: number;
  readonly anchor: AnchorId;
  /** A deck's, when two items' words in one text meet: the words from one through the other, one edit's expect. */
  readonly cover?: string;
}

/** A block the batch targets changed after the draft the batch read. */
export interface StaleTarget {
  readonly code: "stale_target";
  readonly anchor: AnchorId;
  readonly base: DraftRev;
  readonly current: DraftRev;
  readonly textNow: string;
  /** The block's match text, set when textNow is its line (lineMarks): what retryFor finds expect in. */
  readonly matchNow?: string;
  readonly by:
    | { readonly kind: "your_op"; readonly op: OpId }
    | { readonly kind: "person"; readonly actor: ToolActor };
}
/** T1: an edit with no anchor whose `expect` occurs nowhere doc.search searches. */
export interface TextNotFound {
  readonly code: "text_not_found";
  readonly index: number;
  readonly expect: string;
  /** The closest text the search found and its first differing character, as expected_text_mismatch gives them. */
  readonly closest: {
    readonly anchor: AnchorId;
    readonly text: string;
    readonly differs: string;
  } | null;
  /** The units doc.search does not search, as it counts them: text boxes, floating pictures, block controls. */
  readonly notSearched: number;
  /** A deck's: the slide `slide` named, null for the whole deck, and the closest spans. */
  readonly deck?: { readonly slide: number | null; readonly closest: readonly TextMatch[] };
}
/** T1: an edit with no anchor whose `expect` occurs more than once. No corrected call: the tool cannot choose. */
export interface TextMatchesSeveral {
  readonly code: "text_matches_several";
  readonly index: number;
  readonly expect: string;
  readonly candidates: readonly {
    readonly anchor: AnchorId;
    readonly occurrence: number;
    readonly place: Place;
    readonly text: string;
  }[];
  /** A deck's: the slide `slide` named, null for the whole deck, and every occurrence; `candidates` is then empty. */
  readonly deck?: { readonly slide: number | null; readonly matches: readonly TextMatch[] };
}
/** A deck match of an edit by text: its unit, slide and role, and the words around it. */
export interface TextMatch {
  readonly anchor: AnchorId;
  readonly slide: number;
  readonly role: string;
  readonly before: string;
  readonly match: string;
  readonly after: string;
}
export const TextMatchSchema: Schema<TextMatch> = z.strictObject({
  anchor: AnchorIdSchema,
  slide: z.number().int().min(1),
  role: z.string(),
  before: z.string(),
  match: z.string(),
  after: z.string(),
});
export const TextMissSchema: Schema<NonNullable<TextNotFound["closest"]>> = z.strictObject({
  anchor: AnchorIdSchema,
  text: z.string(),
  differs: z.string(),
});
export const TextCandidateSchema: Schema<TextMatchesSeveral["candidates"][number]> = z.strictObject(
  {
    anchor: AnchorIdSchema,
    occurrence: z.number().int().min(1),
    place: PlaceSchema,
    text: z.string(),
  },
);
