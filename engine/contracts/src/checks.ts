// The check report, which carries change-card.ts's card; the turn statement is in turn-statement.ts. Every statement
// a check can make is in one closed union, so a grader can test each kind against the package.
import { z } from "zod";
import { CallIdSchema, type Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  AnyTarget,
  CallId,
  CommentKey,
  DraftRev,
  PartName,
  RevisionKey,
} from "@agentic-office/types";
import {
  DisplacedOpSchema,
  OpenRefusalSchema,
  type DisplacedOp,
  type OpenRefusal,
} from "./ledger.ts";
import { RevisionShapeSchema, type RevisionShape } from "./revisions.ts";
import {
  AnchorIdSchema,
  AnyTargetSchema,
  CommentKeySchema,
  DraftRevSchema,
  PartNameSchema,
  RevisionKeySchema,
} from "./schemas.ts";
import {
  ChangeCardSchema,
  NotCheckedSchema,
  type ChangeCard,
  type NotChecked,
} from "./change-card.ts";
import type { FinishInput } from "./tools/inputs.ts";
import { ConstructStatementSchema, type ConstructStatement } from "./construct-checks.ts";
import { DeckStatementSchema, type DeckStatement } from "./deck/checks.ts";
import { PdfStatementSchema, type PdfStatement } from "./pdf/checks.ts";
import { SheetStatementSchema, type SheetStatement } from "./sheet/checks.ts";

/** values and references: a workbook's; layout: a deck's; the last three a PDF's. */
export type CheckId =
  | "package"
  | "honesty"
  | "scope"
  | "round_trip"
  | "claims"
  | "values"
  | "references"
  | "layout"
  | "signatures"
  | "rights"
  | "second_layer";
export interface CheckReport {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly verdict: "pass" | "fail";
  readonly ran: readonly CheckId[];
  /** Always present. A Word report lists all four. */
  readonly notChecked: readonly NotChecked[];
  readonly results: readonly CheckResult[];
  readonly card: ChangeCard;
}
export interface CheckResult {
  readonly check: CheckId;
  /** silent: the check lacked the facts and says nothing. */
  readonly state: "pass" | "fail" | "silent";
  readonly statements: readonly CheckStatement[];
}
export type CheckStatement =
  | { readonly kind: "package.part_not_well_formed"; readonly part: PartName }
  | {
      readonly kind: "package.duplicate_id";
      readonly idKind: "revision" | "bookmark" | "comment" | "para" | "durable" | "drawing";
      readonly id: string;
    }
  | {
      /** w14:paraId at or above 0x80000000, or w16cid:durableId at or above 0x7FFFFFFF. */
      readonly kind: "package.id_out_of_range";
      readonly idKind: "para" | "durable";
      readonly id: string;
    }
  | { readonly kind: "package.broken_relationship"; readonly part: PartName; readonly rel: string }
  | {
      readonly kind: "package.marker_unclosed";
      readonly marker: "comment_range" | "bookmark" | "field";
      readonly id: string;
    }
  | {
      readonly kind: "honesty.reject_differs";
      readonly anchor: AnchorId;
      readonly base: string;
      readonly got: string;
    }
  | {
      readonly kind: "honesty.accept_differs";
      readonly anchor: AnchorId;
      readonly receipt: string;
      readonly got: string;
    }
  | { readonly kind: "honesty.foreign_revision_changed"; readonly rev: RevisionKey }
  | {
      /** Rejecting the turn's own changes gives other properties or structure than the base with its decisions. */
      readonly kind: "honesty.properties_differ";
      readonly anchor: AnchorId | null;
      readonly what: "paragraph" | "run" | "table" | "row" | "cell" | "section";
      readonly base: string;
      readonly got: string;
    }
  | { readonly kind: "honesty.decision_missing"; readonly rev: RevisionKey }
  | {
      readonly kind: "honesty.own_revision_unsafe";
      readonly rev: RevisionKey;
      readonly shape: RevisionShape;
    }
  | {
      /** A comment the base holds changed, other than its thread resolved by this turn's own resolve. */
      readonly kind: "honesty.comment_changed";
      readonly comment: CommentKey;
      readonly what: "text" | "author" | "date" | "thread" | "resolved" | "removed";
    }
  | { readonly kind: "honesty.comment_undeclared"; readonly comment: CommentKey }
  | {
      /** A comment write the turn's results declared that the draft does not hold. */
      readonly kind: "honesty.comment_missing";
      readonly anchor: AnchorId;
      readonly text: string;
    }
  /** A new revision whose author or date is not the turn's stamp, in either mode: undo finds a turn's revisions by it. */
  | { readonly kind: "honesty.wrong_author"; readonly rev: RevisionKey; readonly author: string }
  | { readonly kind: "scope.unreceipted_change"; readonly anchor: AnchorId }
  | { readonly kind: "scope.part_rewritten"; readonly part: PartName }
  | { readonly kind: "round_trip.anchor_lost"; readonly anchor: AnchorId }
  | { readonly kind: "round_trip.revision_lost"; readonly rev: RevisionKey }
  | { readonly kind: "claims.mismatch"; readonly mismatch: ClaimMismatch }
  | { readonly kind: "claims.missing"; readonly landed: number }
  | ConstructStatement
  | SheetStatement
  | DeckStatement
  | PdfStatement;
/**
 * Here, because CheckStatement needs it and claim.ts needs this file. A target is the format's: a workbook names cells
 * where Word names a block's anchor.
 */
export type ClaimMismatch =
  | { readonly kind: "changed_not_claimed"; readonly anchor: AnyTarget }
  | { readonly kind: "claimed_not_changed"; readonly anchor: string }
  | { readonly kind: "claimed_text_not_in_block"; readonly anchor: AnyTarget; readonly now: string }
  /** A deleted block is claimed with now "". */
  | {
      readonly kind: "claimed_text_of_deleted_block";
      readonly anchor: AnyTarget;
      readonly now: string;
    }
  /** T2: a claim with no anchor whose `now` no block this turn changed holds, or several do. */
  | { readonly kind: "claimed_text_not_in_change"; readonly now: string }
  | {
      readonly kind: "claimed_text_not_unique";
      readonly now: string;
      readonly anchors: readonly AnyTarget[];
    }
  | {
      readonly kind: "outcome_contradicts_receipts";
      readonly claimed: FinishInput["outcome"];
      readonly landed: number;
    }
  | { readonly kind: "gap_not_disclosed"; readonly gap: OpenRefusal | DisplacedOp }
  | { readonly kind: "absence_without_search" }
  | { readonly kind: "unresolved_unknown"; readonly call: CallId }
  | { readonly kind: "question_without_evidence"; readonly anchor: string }
  /** A workbook's new error, or a cell a result marked not computed, that the claim leaves out of unverified. */
  | { readonly kind: "new_error_not_disclosed"; readonly at: string; readonly error: string }
  | { readonly kind: "not_computed_not_disclosed"; readonly at: string }
  /** A deck's layout defect a write added, in neither unverified nor notDone. */
  | {
      readonly kind: "layout_defect_not_disclosed";
      readonly anchor: AnchorId;
      readonly defect: "overflow" | "overlap" | "off_slide";
    }
  /** A PDF's redaction marks still waiting for review, not in unverified. */
  | { readonly kind: "pending_marks_not_disclosed"; readonly marks: readonly AnchorId[] };

export const CheckIdSchema: Schema<CheckId> = z.enum([
  "package",
  "honesty",
  "scope",
  "round_trip",
  "claims",
  "values",
  "references",
  "layout",
  "signatures",
  "rights",
  "second_layer",
]);
export const ClaimMismatchSchema: Schema<ClaimMismatch> = z.union([
  z.strictObject({ kind: z.literal("changed_not_claimed"), anchor: AnyTargetSchema }),
  z.strictObject({ kind: z.literal("claimed_not_changed"), anchor: z.string() }),
  z.strictObject({
    kind: z.literal("claimed_text_not_in_block"),
    anchor: AnyTargetSchema,
    now: z.string(),
  }),
  z.strictObject({
    kind: z.literal("claimed_text_of_deleted_block"),
    anchor: AnyTargetSchema,
    now: z.string(),
  }),
  z.strictObject({ kind: z.literal("claimed_text_not_in_change"), now: z.string() }),
  z.strictObject({
    kind: z.literal("claimed_text_not_unique"),
    now: z.string(),
    anchors: z.array(AnyTargetSchema),
  }),
  z.strictObject({
    kind: z.literal("outcome_contradicts_receipts"),
    claimed: z.enum(["edited", "no_change", "asked", "declined"]),
    landed: z.number().int().min(0),
  }),
  z.strictObject({
    kind: z.literal("gap_not_disclosed"),
    gap: z.union([OpenRefusalSchema, DisplacedOpSchema]),
  }),
  z.strictObject({ kind: z.literal("absence_without_search") }),
  z.strictObject({ kind: z.literal("unresolved_unknown"), call: CallIdSchema }),
  z.strictObject({ kind: z.literal("question_without_evidence"), anchor: z.string() }),
  z.strictObject({ kind: z.literal("new_error_not_disclosed"), at: z.string(), error: z.string() }),
  z.strictObject({ kind: z.literal("not_computed_not_disclosed"), at: z.string() }),
  z.strictObject({
    kind: z.literal("layout_defect_not_disclosed"),
    anchor: AnchorIdSchema,
    defect: z.enum(["overflow", "overlap", "off_slide"]),
  }),
  z.strictObject({
    kind: z.literal("pending_marks_not_disclosed"),
    marks: z.array(AnchorIdSchema).min(1),
  }),
]);
export const CheckStatementSchema: Schema<CheckStatement> = z.union([
  z.strictObject({ kind: z.literal("package.part_not_well_formed"), part: PartNameSchema }),
  z.strictObject({
    kind: z.literal("package.duplicate_id"),
    idKind: z.enum(["revision", "bookmark", "comment", "para", "durable", "drawing"]),
    id: z.string(),
  }),
  z.strictObject({
    kind: z.literal("package.id_out_of_range"),
    idKind: z.enum(["para", "durable"]),
    id: z.string(),
  }),
  z.strictObject({
    kind: z.literal("package.broken_relationship"),
    part: PartNameSchema,
    rel: z.string(),
  }),
  z.strictObject({
    kind: z.literal("package.marker_unclosed"),
    marker: z.enum(["comment_range", "bookmark", "field"]),
    id: z.string(),
  }),
  z.strictObject({
    kind: z.literal("honesty.reject_differs"),
    anchor: AnchorIdSchema,
    base: z.string(),
    got: z.string(),
  }),
  z.strictObject({
    kind: z.literal("honesty.accept_differs"),
    anchor: AnchorIdSchema,
    receipt: z.string(),
    got: z.string(),
  }),
  z.strictObject({ kind: z.literal("honesty.foreign_revision_changed"), rev: RevisionKeySchema }),
  z.strictObject({
    kind: z.literal("honesty.properties_differ"),
    anchor: z.nullable(AnchorIdSchema),
    what: z.enum(["paragraph", "run", "table", "row", "cell", "section"]),
    base: z.string(),
    got: z.string(),
  }),
  z.strictObject({ kind: z.literal("honesty.decision_missing"), rev: RevisionKeySchema }),
  z.strictObject({
    kind: z.literal("honesty.own_revision_unsafe"),
    rev: RevisionKeySchema,
    shape: RevisionShapeSchema,
  }),
  z.strictObject({
    kind: z.literal("honesty.comment_changed"),
    comment: CommentKeySchema,
    what: z.enum(["text", "author", "date", "thread", "resolved", "removed"]),
  }),
  z.strictObject({ kind: z.literal("honesty.comment_undeclared"), comment: CommentKeySchema }),
  z.strictObject({
    kind: z.literal("honesty.comment_missing"),
    anchor: AnchorIdSchema,
    text: z.string(),
  }),
  z.strictObject({
    kind: z.literal("honesty.wrong_author"),
    rev: RevisionKeySchema,
    author: z.string(),
  }),
  z.strictObject({ kind: z.literal("scope.unreceipted_change"), anchor: AnchorIdSchema }),
  z.strictObject({ kind: z.literal("scope.part_rewritten"), part: PartNameSchema }),
  z.strictObject({ kind: z.literal("round_trip.anchor_lost"), anchor: AnchorIdSchema }),
  z.strictObject({ kind: z.literal("round_trip.revision_lost"), rev: RevisionKeySchema }),
  z.strictObject({ kind: z.literal("claims.mismatch"), mismatch: ClaimMismatchSchema }),
  z.strictObject({ kind: z.literal("claims.missing"), landed: z.number().int().min(0) }),
  ConstructStatementSchema,
  SheetStatementSchema,
  DeckStatementSchema,
  PdfStatementSchema,
]);
export const CheckResultSchema: Schema<CheckResult> = z.strictObject({
  check: CheckIdSchema,
  state: z.enum(["pass", "fail", "silent"]),
  statements: z.array(CheckStatementSchema),
});
export const CheckReportSchema: Schema<CheckReport> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  verdict: z.enum(["pass", "fail"]),
  ran: z.array(CheckIdSchema),
  notChecked: z.array(NotCheckedSchema),
  results: z.array(CheckResultSchema),
  card: ChangeCardSchema,
});
export * from "./turn-statement.ts";
