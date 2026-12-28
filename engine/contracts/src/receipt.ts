// The receipt: every write returns exactly one of applied, refused or unknown. There is no partial.
import { z } from "zod";
import {
  ToolActorSchema,
  CallIdSchema,
  CorrectedCallSchema,
  UnknownSchema,
  type CorrectedCall,
  type Schema,
  type Unknown,
} from "@agentic-office/tools";
import type {
  AnchorId,
  CallId,
  ChangeMode,
  CommentKey,
  DocOp,
  DraftRev,
  IdempotencyKey,
  OpId,
  PartName,
  RevisionKey,
  StoryScope,
  ToolActor,
} from "@agentic-office/types";
import { PlainNextStepSchema, type NextStep } from "./codes.ts";
import { TurnLedgerSchema, type TurnLedger } from "./ledger.ts";
import { ParaFactsSchema, type ParaFacts } from "./para-facts.ts";
import { ReceiptNoteSchema, type ReceiptNote } from "./receipt-notes.ts";
import { DOC_OP_KINDS, ReviewDecisionSchema, type ReviewDecision } from "./ops.ts";
import {
  MarkSchema,
  PersonChangeNoteSchema,
  PlaceSchema,
  ProjectedBlockSchema,
  type Mark,
  type PersonChangeNote,
  type Place,
  type ProjectedBlock,
} from "./projection.ts";
import { RefusalReasonSchema, type RefusalReason } from "./refusal.ts";
import {
  AnchorIdSchema,
  ChangeModeSchema,
  CommentKeySchema,
  DraftRevSchema,
  IdempotencyKeySchema,
  opt,
  OpIdSchema,
  PartNameSchema,
  RevisionKeySchema,
  StoryScopeSchema,
} from "./schemas.ts";

/**
 * Unknown is the transport's outcome, built only by the socket client of @agentic-office/tools. The core never
 * returns it.
 */
export type WriteResult = Applied | Refused | Unknown;

/** What every format's receipt holds. A workbook's is SheetApplied in sheet/receipt.ts. */
export interface AppliedEnvelope<Note = ReceiptNote> {
  readonly outcome: "applied";
  readonly call: CallId;
  readonly key: IdempotencyKey;
  /**
   * true: an earlier call with the same key whose ops are all live. Nothing new written. asked, changed and revisions
   * are the stored ones; draft, turn and changedSinceBase are current.
   */
  readonly replayed: boolean;
  readonly actor: ToolActor;
  /** A literal. There is one write path. */
  readonly via: "core";
  readonly draft: { readonly before: DraftRev; readonly after: DraftRev };
  readonly notes: readonly Note[];
  readonly changedSinceBase: readonly PersonChangeNote[];
  readonly turn: TurnLedger;
}
/** Word's receipt. No Word session writes `format`, so a stored receipt parses as it did. */
export interface Applied extends AppliedEnvelope {
  readonly format?: "docx";
  readonly mode: ChangeMode;
  /** One per op, in the order sent. */
  readonly asked: readonly AskedChange[];
  /** Every block that differs from the draft before. */
  readonly changed: readonly ChangedUnit[];
  readonly revisions: readonly RevisionKey[];
  /** Other authors' revisions a batch accepted or rejected; empty for an edit. */
  readonly decisions: readonly ReviewDecision[];
  readonly surfaces: readonly SurfaceFact[];
}
export interface AskedChange {
  readonly op: OpId;
  readonly kind: DocOp["op"];
  /** For an insert, the new blocks' anchors. */
  readonly anchors: readonly AnchorId[];
  readonly evidence: {
    /** The block's match text, re-read from the reopened draft. */
    readonly before: string;
    readonly after: string;
    /** after as its line prints it, with its marks: set when lineMarks is on. */
    readonly marked?: string;
    /** before as its line printed it in the draft before, set as `marked` is. */
    readonly markedBefore?: string;
    readonly matched: { readonly occurrence: number; readonly of: number } | null;
    readonly landedAs: { readonly insertedWords: number; readonly deletedWords: number };
    /** What became of the block's atoms and other authors' changes: "⟦fn 2⟧ in place", "⟦fn 3⟧ deleted" */
    readonly kept: readonly string[];
  };
  /** An insert's new blocks as doc.read with grid projects them, so each prints beside its anchor. */
  readonly blocks?: readonly ProjectedBlock[];
}
/** What a format op changes in a block (doc.format). */
export type FormatWhat = "style" | "list" | "run" | "paragraph";
/** A run of the formatted span: its text, its marks and its character style's name, after every pending change. */
export interface FormattedRun {
  readonly text: string;
  readonly marks: readonly Mark[];
  readonly characterStyle: string | null;
}
/** A block's formatting as a format receipt names it. list.label null: label not computed. */
export interface FormatFacts {
  /** The paragraph's own style's name, also in a table cell, where the projection shows the table's style. */
  readonly style: string;
  readonly list: {
    readonly listId: number;
    readonly level: number;
    readonly label: string | null;
  } | null;
  /** The runs a run format names; empty when no run format touched the block. */
  readonly runs: readonly FormattedRun[];
  /** Its spacing, when a paragraph format named the block. */
  readonly paragraph?: ParaFacts;
}
/** place is the current place, after every op in the batch. */
export type ChangedUnit =
  | {
      readonly change: "text";
      readonly anchor: AnchorId;
      readonly place: Place;
      readonly before: string;
      readonly after: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "inserted";
      readonly anchor: AnchorId;
      readonly place: Place;
      readonly after: string;
      readonly actor: ToolActor;
    }
  | {
      readonly change: "deleted";
      readonly anchor: AnchorId;
      readonly place: Place;
      readonly before: string;
      readonly actor: ToolActor;
    }
  | {
      /** A comment written on the block `anchor`, where its thread is listed. Not a tracked change. */
      readonly change: "comment";
      readonly action: "add" | "reply" | "resolve" | "reopen" | "reword" | "delete";
      readonly anchor: AnchorId;
      readonly place: Place;
      readonly comment: CommentKey;
      /** The text the thread is on. */
      readonly quote: string;
      /** The new or reworded comment's text; else the thread's first comment's. */
      readonly text: string;
      readonly actor: ToolActor;
    }
  | {
      /** A block whose formatting a doc.format op changed. Its text is as it was. */
      readonly change: "format";
      readonly anchor: AnchorId;
      readonly place: Place;
      readonly what: readonly FormatWhat[];
      readonly text: string;
      readonly before: FormatFacts;
      readonly after: FormatFacts;
      readonly actor: ToolActor;
    };
/** A story or a package part a receipt states a fact about. */
export type ReceiptSurface = { readonly story: StoryScope } | { readonly part: PartName };
export type SurfaceFact =
  | {
      readonly surface: ReceiptSurface;
      readonly state: "proven_changed";
      readonly proof: "block_diff";
    }
  | {
      readonly surface: ReceiptSurface;
      readonly state: "proven_unchanged";
      readonly proof: "bytes_equal" | "blocks_equal";
    }
  | { readonly surface: ReceiptSurface; readonly state: "not_proven" };
export interface RefusedBase {
  readonly outcome: "refused";
  /** A literal. A refusal never writes. */
  readonly written: false;
  readonly call: CallId;
  /** The current draft, unchanged. */
  readonly draft: DraftRev;
  readonly reason: RefusalReason;
  readonly changedSinceBase: readonly PersonChangeNote[];
  readonly turn: TurnLedger;
}
/** next is send_corrected_call exactly when retryFor returned a call. */
export type Refused =
  | (RefusedBase & { readonly next: "send_corrected_call"; readonly sendInstead: CorrectedCall })
  | (RefusedBase & {
      readonly next: Exclude<NextStep, "send_corrected_call">;
      readonly sendInstead: null;
    });

export const AskedChangeSchema: Schema<AskedChange> = z.strictObject({
  op: OpIdSchema,
  kind: z.enum(DOC_OP_KINDS),
  anchors: z.array(AnchorIdSchema),
  evidence: z.strictObject({
    before: z.string(),
    after: z.string(),
    marked: opt(z.string()),
    markedBefore: opt(z.string()),
    matched: z
      .strictObject({ occurrence: z.number().int().min(1), of: z.number().int().min(1) })
      .nullable(),
    landedAs: z.strictObject({
      insertedWords: z.number().int().min(0),
      deletedWords: z.number().int().min(0),
    }),
    kept: z.array(z.string()),
  }),
  blocks: opt(z.array(ProjectedBlockSchema)),
});
export const FormatWhatSchema: Schema<FormatWhat> = z.enum(["style", "list", "run", "paragraph"]);
export const FormatFactsSchema: Schema<FormatFacts> = z.strictObject({
  style: z.string(),
  list: z
    .strictObject({
      listId: z.number().int(),
      level: z.number().int().min(0).max(8),
      label: z.string().nullable(),
    })
    .nullable(),
  runs: z.array(
    z.strictObject({
      text: z.string(),
      marks: z.array(MarkSchema),
      characterStyle: z.string().nullable(),
    }),
  ),
  paragraph: opt(ParaFactsSchema),
});
export const ChangedUnitSchema: Schema<ChangedUnit> = z.union([
  z.strictObject({
    change: z.literal("text"),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
    before: z.string(),
    after: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("inserted"),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
    after: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("deleted"),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
    before: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("comment"),
    action: z.enum(["add", "reply", "resolve", "reopen", "reword", "delete"]),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
    comment: CommentKeySchema,
    quote: z.string(),
    text: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("format"),
    anchor: AnchorIdSchema,
    place: PlaceSchema,
    what: z.array(FormatWhatSchema),
    text: z.string(),
    before: FormatFactsSchema,
    after: FormatFactsSchema,
    actor: ToolActorSchema,
  }),
]);
export const ReceiptSurfaceSchema: Schema<ReceiptSurface> = z.union([
  z.strictObject({ story: StoryScopeSchema }),
  z.strictObject({ part: PartNameSchema }),
]);
export const SurfaceFactSchema: Schema<SurfaceFact> = z.union([
  z.strictObject({
    surface: ReceiptSurfaceSchema,
    state: z.literal("proven_changed"),
    proof: z.literal("block_diff"),
  }),
  z.strictObject({
    surface: ReceiptSurfaceSchema,
    state: z.literal("proven_unchanged"),
    proof: z.enum(["bytes_equal", "blocks_equal"]),
  }),
  z.strictObject({ surface: ReceiptSurfaceSchema, state: z.literal("not_proven") }),
]);
export const AppliedSchema: Schema<Applied> = z.strictObject({
  format: opt(z.literal("docx")),
  outcome: z.literal("applied"),
  call: CallIdSchema,
  key: IdempotencyKeySchema,
  replayed: z.boolean(),
  actor: ToolActorSchema,
  mode: ChangeModeSchema,
  via: z.literal("core"),
  draft: z.strictObject({ before: DraftRevSchema, after: DraftRevSchema }),
  asked: z.array(AskedChangeSchema),
  changed: z.array(ChangedUnitSchema),
  revisions: z.array(RevisionKeySchema),
  decisions: z.array(ReviewDecisionSchema),
  surfaces: z.array(SurfaceFactSchema),
  notes: z.array(ReceiptNoteSchema),
  changedSinceBase: z.array(PersonChangeNoteSchema),
  turn: TurnLedgerSchema,
});
const refusedBase = {
  outcome: z.literal("refused"),
  written: z.literal(false),
  call: CallIdSchema,
  draft: DraftRevSchema,
  reason: RefusalReasonSchema,
  changedSinceBase: z.array(PersonChangeNoteSchema),
  turn: TurnLedgerSchema,
};
export const RefusedSchema: Schema<Refused> = z.union([
  z.strictObject({
    ...refusedBase,
    next: z.literal("send_corrected_call"),
    sendInstead: CorrectedCallSchema,
  }),
  z.strictObject({ ...refusedBase, next: PlainNextStepSchema, sendInstead: z.null() }),
]);
export const WriteResultSchema: Schema<WriteResult> = z.union([
  AppliedSchema,
  RefusedSchema,
  UnknownSchema,
]);
