// What the read tools return. The host validates each against its schema; the model reads rendered text.
import { z } from "zod";
import { SourceAnchorSchema, type Schema, type SourceAnchor } from "@agentic-office/tools";
import type { AnchorId, ChangeMode, DraftRev, FileId, StoryScope } from "@agentic-office/types";
import { CONSTRUCT_IDS, type ConstructId } from "../coverage.ts";
import { TurnLedgerSchema, type TurnLedger } from "../ledger.ts";
import { StoryPlaceSchema, type StoryPlace } from "../placement.ts";
import {
  EditabilitySchema,
  PlaceSchema,
  ProjectionHeaderSchema,
  ProjectionSchema,
  TextBlockSchema,
  type Editability,
  type Place,
  type Projection,
  type ProjectionHeader,
  type TextBlock,
} from "../projection.ts";
import {
  ProtectedPartSchema,
  SlotCandidateSchema,
  type ProtectedPart,
  type SlotCandidate,
} from "../refusal.ts";
import { RevisionEntrySchema, type RevisionEntry } from "../revisions.ts";
import {
  AnchorIdSchema,
  ChangeModeSchema,
  DraftRevSchema,
  FileIdSchema,
  opt,
  StoryScopeSchema,
} from "../schemas.ts";
import {
  OutlineInputSchema,
  SearchQuerySchema,
  type OutlineInput,
  type SearchQuery,
} from "./inputs.ts";

export type OutlineOutput = { readonly documents: readonly DocSummary[] } | DocOutline;
export interface DocSummary {
  readonly doc: string;
  readonly file: FileId;
  readonly blocks: number;
  readonly mode: ChangeMode;
  readonly draftOpen: boolean;
}
export interface DocOutline {
  readonly header: ProjectionHeader;
  readonly blocks: number;
  readonly headings: readonly {
    readonly anchor: AnchorId;
    readonly level: number;
    readonly label: string | null;
    readonly text: string;
    /** The text as its line prints it, with its marks: set when lineMarks is on. */
    readonly marked?: string;
    readonly blocks: number;
    readonly pendingByOthers: number;
  }[];
  readonly counts: { readonly [K in ConstructId]?: number };
  /** Of counts["comment.thread"], which counts each w:comment, the ones that reply to another. */
  readonly replies: number;
  readonly stories: readonly {
    readonly scope: StoryScope;
    readonly blocks: number;
    readonly editable: Editability;
    /** A header's or footer's sections and pages. */
    readonly shows?: readonly StoryPlace[];
    /** What protects a story that is protected_part. */
    readonly part?: ProtectedPart;
  }[];
  readonly pendingRevisions: { readonly yours: number; readonly others: number };
  /** The names doc.fill takes: content controls by tag, merge fields and {{name}} tags. */
  readonly slots: readonly SlotCandidate[];
  readonly protectedParts: readonly ProtectedPart[];
  readonly turn: TurnLedger;
  /** Headings deeper than depth, or past the result budget. */
  readonly notListed: number;
  readonly footer:
    | { readonly complete: true }
    | { readonly complete: false; readonly next: OutlineInput };
  readonly sources: readonly SourceAnchor[];
}
/** A block that shows a listed change: where it is and its text, as a receipt names a block. */
export interface ListedBlock {
  readonly anchor: AnchorId;
  readonly place: Place;
  readonly text: string;
}
/** doc.review's "list": the registry's entries the filters keep, in document order, and the blocks that show them. */
export interface RevisionList {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly revisions: readonly RevisionEntry[];
  readonly blocks: readonly ListedBlock[];
  readonly turn: TurnLedger;
}
export interface ReadOutput {
  readonly projection: Projection;
  readonly sources: readonly SourceAnchor[];
}
export interface SearchOutput {
  readonly header: ProjectionHeader;
  /** The query as the search ran it. The first line names it. */
  readonly query: SearchQuery;
  /** The heading whose section was searched, or null: every text part. */
  readonly within: AnchorId | null;
  /** A literal. Search never reads a window. */
  readonly searched: "whole_document";
  /** Opaque units whose text the search cannot read. Printed before END. */
  readonly notSearched: readonly {
    readonly construct: "textbox" | "drawing.floating" | "control.block";
    readonly count: number;
  }[];
  /** The exact count, even when hits are cut at limit. */
  readonly total: number;
  readonly hits: readonly SearchHit[];
  /** The full text of every matched block, so expect needs no read. */
  readonly blocks: readonly TextBlock[];
  /** false when total exceeds limit. */
  readonly complete: boolean;
  readonly sources: readonly SourceAnchor[];
}
export interface SearchHit {
  readonly anchor: AnchorId;
  readonly scope: StoryScope;
  readonly place: Place;
  /** The nth match in this block, of how many. */
  readonly occurrence: number;
  readonly of: number;
  readonly before: string;
  readonly match: string;
  readonly after: string;
  /** before, match and after as the line prints them, with their marks: set when lineMarks is on. */
  readonly marked?: { readonly before: string; readonly match: string; readonly after: string };
  /** true when the match needed look-alike folding. */
  readonly folded: boolean;
  readonly editable: Editability;
  /** In a header or footer: its sections and pages. */
  readonly shows?: readonly StoryPlace[];
  /** In a table: its row's first cell's text and its column's header cell's, "" for none. */
  readonly names?: { readonly row: string; readonly column: string };
  /** In a comment: its author, whether it replies, and the block its thread is listed under. */
  readonly comment?: {
    readonly author: string;
    readonly reply: boolean;
    readonly on: AnchorId | null;
  };
}

const count = z.number().int().min(0);
export const DocSummarySchema: Schema<DocSummary> = z.strictObject({
  doc: z.string(),
  file: FileIdSchema,
  blocks: count,
  mode: ChangeModeSchema,
  draftOpen: z.boolean(),
});
export const DocOutlineSchema: Schema<DocOutline> = z.strictObject({
  header: ProjectionHeaderSchema,
  blocks: count,
  headings: z.array(
    z.strictObject({
      anchor: AnchorIdSchema,
      level: z.number().int().min(1),
      label: z.string().nullable(),
      text: z.string(),
      marked: opt(z.string()),
      blocks: count,
      pendingByOthers: count,
    }),
  ),
  counts: z.partialRecord(z.enum(CONSTRUCT_IDS), count),
  replies: count,
  stories: z.array(
    z.strictObject({
      scope: StoryScopeSchema,
      blocks: count,
      editable: EditabilitySchema,
      shows: opt(z.array(StoryPlaceSchema)),
      part: opt(ProtectedPartSchema),
    }),
  ),
  pendingRevisions: z.strictObject({ yours: count, others: count }),
  slots: z.array(SlotCandidateSchema),
  protectedParts: z.array(ProtectedPartSchema),
  turn: TurnLedgerSchema,
  notListed: count,
  footer: z.union([
    z.strictObject({ complete: z.literal(true) }),
    z.strictObject({ complete: z.literal(false), next: OutlineInputSchema }),
  ]),
  sources: z.array(SourceAnchorSchema),
});
export const OutlineOutputSchema: Schema<OutlineOutput> = z.union([
  z.strictObject({ documents: z.array(DocSummarySchema) }),
  DocOutlineSchema,
]);
export const ListedBlockSchema: Schema<ListedBlock> = z.strictObject({
  anchor: AnchorIdSchema,
  place: PlaceSchema,
  text: z.string(),
});
export const RevisionListSchema: Schema<RevisionList> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  revisions: z.array(RevisionEntrySchema),
  blocks: z.array(ListedBlockSchema),
  turn: TurnLedgerSchema,
});
export const ReadOutputSchema: Schema<ReadOutput> = z.strictObject({
  projection: ProjectionSchema,
  sources: z.array(SourceAnchorSchema),
});
export const SearchHitSchema: Schema<SearchHit> = z.strictObject({
  anchor: AnchorIdSchema,
  scope: StoryScopeSchema,
  place: PlaceSchema,
  occurrence: z.number().int().min(1),
  of: z.number().int().min(1),
  before: z.string(),
  match: z.string(),
  after: z.string(),
  marked: opt(z.strictObject({ before: z.string(), match: z.string(), after: z.string() })),
  folded: z.boolean(),
  editable: EditabilitySchema,
  shows: opt(z.array(StoryPlaceSchema)),
  names: opt(z.strictObject({ row: z.string(), column: z.string() })),
  comment: opt(
    z.strictObject({ author: z.string(), reply: z.boolean(), on: z.nullable(AnchorIdSchema) }),
  ),
});
export const SearchOutputSchema: Schema<SearchOutput> = z.strictObject({
  header: ProjectionHeaderSchema,
  query: SearchQuerySchema,
  within: z.nullable(AnchorIdSchema),
  searched: z.literal("whole_document"),
  notSearched: z.array(
    z.strictObject({
      construct: z.enum(["textbox", "drawing.floating", "control.block"]),
      count: z.number().int().min(1),
    }),
  ),
  total: count,
  hits: z.array(SearchHitSchema),
  blocks: z.array(TextBlockSchema),
  complete: z.boolean(),
  sources: z.array(SourceAnchorSchema),
});
