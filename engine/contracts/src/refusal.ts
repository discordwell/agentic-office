// The refusal reasons. Each carries what the model needs to act without another read where that is possible.
import { z } from "zod";
import { ToolActorSchema, CallIdSchema, type Schema } from "@agentic-office/tools";
import type {
  AnchorFate,
  AnchorId,
  AnyTarget,
  CallId,
  OpId,
  RevisionKey,
  StoryScope,
} from "@agentic-office/types";
import { CreateRefusalSchema, type CreateRefusal, type RefusalCode } from "./codes.ts";
import { ConstructIdSchema, type ConstructId } from "./coverage.ts";
import { DisplacedOpSchema, type DisplacedOp } from "./ledger.ts";
import {
  AnchorCandidateSchema,
  CapabilitySchema,
  InputIssueSchema,
  LimitKindSchema,
  ListedCommentSchema,
  MismatchedExpectSchema,
  NoChangeWhySchema,
  ProtectedPartSchema,
  RevisionCandidateSchema,
  StyleCandidateSchema,
  SlotCandidateSchema,
  TextCandidateSchema,
  TextMatchSchema,
  TextMissSchema,
  type AnchorCandidate,
  type BatchOverlap,
  type Capability,
  type InputIssue,
  type LimitKind,
  type ListedComment,
  type MismatchedExpect,
  type NoChangeWhy,
  type ProtectedPart,
  type RevisionCandidate,
  type StyleCandidate,
  type SlotCandidate,
  type StaleTarget,
  type TextMatchesSeveral,
  type TextNotFound,
} from "./refusal-fields.ts";
import { PendingChangeSchema, type PendingChange } from "./pending.ts";
import { RevisionShapeSchema, type RevisionShape } from "./revisions.ts";
import { DeckRefusalSchema, type DeckRefusal } from "./deck/refusal.ts";
import { PdfRefusalSchema, type PdfRefusal } from "./pdf/refusal-schema.ts";
import { SheetRefusalSchema, type SheetRefusal } from "./sheet/refusal.ts";
import {
  AnchorFateSchema,
  AnchorIdSchema,
  AnyTargetSchema,
  DraftRevSchema,
  opt,
  OpIdSchema,
  RevisionKeySchema,
  StoryScopeSchema,
} from "./schemas.ts";
export * from "./refusal-fields.ts";
export type RefusalReason =
  | {
      readonly code: "document_not_found";
      readonly doc: string;
      readonly candidates: readonly string[];
    }
  | {
      readonly code: "anchor_malformed";
      readonly given: string;
      readonly why: "bad_length" | "bad_alphabet" | "bad_check_char";
      readonly didYouMean: readonly AnchorCandidate[];
    }
  | {
      readonly code: "anchor_not_found";
      readonly anchor: string;
      readonly fate: AnchorFate;
      readonly candidates: readonly AnchorCandidate[];
    }
  | {
      readonly code: "expected_text_mismatch";
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly blockText: string;
      readonly closest: { readonly text: string; readonly differs: string } | null;
      readonly elsewhere: readonly AnchorCandidate[];
      /** A deck's: the slide of the unit sent; the call's other units whose text does not hold their expect. */
      readonly slide?: number;
      readonly others?: readonly MismatchedExpect[];
    }
  | {
      readonly code: "ambiguous_occurrence";
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly matches: readonly {
        readonly occurrence: number;
        readonly before: string;
        readonly match: string;
        readonly after: string;
      }[];
      /** A longer quote of the first place that is found once; absent where no short one is. */
      readonly once?: string;
    }
  | TextNotFound
  | TextMatchesSeveral
  | StaleTarget
  | { readonly code: "no_change"; readonly index: number; readonly why: NoChangeWhy }
  | { readonly code: "protected_part"; readonly anchor: AnchorId; readonly part: ProtectedPart }
  | { readonly code: "read_only_scope"; readonly anchor: AnchorId; readonly scope: StoryScope }
  | { readonly code: "opaque_target"; readonly anchor: AnchorId; readonly construct: ConstructId }
  | {
      readonly code: "would_drop_atom";
      readonly anchor: AnchorId;
      readonly atoms: readonly string[];
      readonly how: "missing" | "reordered" | "added";
    }
  | {
      readonly code: "overlaps_foreign_revision";
      readonly anchor: AnchorId;
      readonly revision: PendingChange;
    }
  | {
      readonly code: "unsafe_revision_shape";
      /** null: a review named a revision no block shows, such as the body's last section properties. */
      readonly anchor: AnchorId | null;
      readonly shape: RevisionShape;
      /** The revision a review refused to decide. */
      readonly rev?: RevisionKey;
    }
  | {
      readonly code: "markup_in_text";
      readonly index: number;
      readonly found: "anchor" | "atom_token" | "xml" | "search_mark";
      readonly at: number;
    }
  | BatchOverlap
  | { readonly code: "revert_blocked"; readonly op: OpId; readonly dependents: readonly OpId[] }
  | {
      readonly code: "reapply_displaced";
      readonly anchor: AnyTarget;
      readonly displaced: DisplacedOp;
    }
  | {
      readonly code: "unsupported_in_v1";
      readonly capability: Capability;
      readonly anchor: AnchorId | null;
      /** The workbook cell a formula was typed for. */
      readonly at?: string;
    }
  | { readonly code: "invalid_input"; readonly issues: readonly InputIssue[] }
  | {
      readonly code: "limit_exceeded";
      readonly limit: LimitKind;
      readonly max: number;
      readonly got: number;
    }
  | { readonly code: "turn_closed"; readonly closedBy: CallId | "end_of_turn" }
  | {
      /** A review named revisions this turn wrote: doc.revert takes them back exactly. */
      readonly code: "own_revision";
      readonly revisions: readonly RevisionKey[];
      /** The ops of this turn that wrote them. */
      readonly ops: readonly OpId[];
    }
  | {
      readonly code: "revision_not_found";
      readonly key: string;
      /** Pending changes of other authors in the draft, nearest first. */
      readonly candidates: readonly RevisionCandidate[];
    }
  | {
      readonly code: "core_fault";
      readonly guard: "effect_mismatch" | "post_write_check";
      readonly id: string;
      /** A read-back's: what the line would read once saved, in the folder's words. */
      readonly reads?: string;
    }
  | {
      /** `comment`: the words sent. `listed`: every comment listed under the block. */
      readonly code: "comment_not_found";
      readonly anchor: AnchorId;
      readonly comment: string;
      readonly listed: readonly ListedComment[];
    }
  | {
      /**
       * A style a format names that the document does not define. `latent`: the name is a built-in style the file lists
       * only as a latent exception. `candidates`: the defined styles of that type, nearest names first.
       */
      readonly code: "style_not_found";
      readonly style: string;
      readonly type: "paragraph" | "character" | "table";
      readonly latent: boolean;
      readonly candidates: readonly StyleCandidate[];
    }
  | {
      /** `name`: the name sent. `candidates`: the document's fillable names, nearest first. */
      readonly code: "slot_not_found";
      readonly name: string;
      readonly candidates: readonly SlotCandidate[];
    }
  | {
      /** A new list of contents or caption (NewBlock.contents, NewBlock.caption) with nothing to list, or no place. */
      readonly code: "contents_refused";
      readonly anchor: AnchorId;
      /** "listed": the document has a list of the same, at `list`. "place": only the body's own lines take one. */
      readonly why: "place" | "no_heading" | "no_caption" | "listed";
      readonly list: AnchorId | null;
      /** Why no save brings that list up to date, in words that end a sentence; null where one does. */
      readonly left: string | null;
      /** The blocks that show it and nothing else, which a deletion takes out to make way for a new one; none for a list among other things. */
      readonly lines: readonly AnchorId[];
      /** The labels of the document's captions, each once, in the order they come. */
      readonly labels: readonly string[];
    }
  | SheetRefusal
  | DeckRefusal
  | PdfRefusal
  | CreateRefusal;
// REFUSAL_CODES (a value) and RefusalReason (a type) must name the same codes. These fail to compile if they drift.
type Same<A, B> = [A] extends [B] ? ([B] extends [A] ? true : false) : false;
void (true satisfies Same<RefusalCode, RefusalReason["code"]>);
const index = z.number().int().min(0);
const candidates = z.array(AnchorCandidateSchema);

const WordReasonSchema = z.discriminatedUnion("code", [
  z.strictObject({
    code: z.literal("document_not_found"),
    doc: z.string(),
    candidates: z.array(z.string()),
  }),
  z.strictObject({
    code: z.literal("anchor_malformed"),
    given: z.string(),
    why: z.enum(["bad_length", "bad_alphabet", "bad_check_char"]),
    didYouMean: candidates,
  }),
  z.strictObject({
    code: z.literal("anchor_not_found"),
    anchor: z.string(),
    fate: AnchorFateSchema,
    candidates,
  }),
  z.strictObject({
    code: z.literal("expected_text_mismatch"),
    anchor: AnchorIdSchema,
    expect: z.string(),
    blockText: z.string(),
    closest: z.strictObject({ text: z.string(), differs: z.string() }).nullable(),
    elsewhere: candidates,
    slide: opt(z.number().int().min(1)),
    others: opt(z.array(MismatchedExpectSchema)),
  }),
  z.strictObject({
    code: z.literal("ambiguous_occurrence"),
    anchor: AnchorIdSchema,
    expect: z.string(),
    matches: z.array(
      z.strictObject({
        occurrence: z.number().int().min(1),
        before: z.string(),
        match: z.string(),
        after: z.string(),
      }),
    ),
    once: opt(z.string()),
  }),
  z.strictObject({
    code: z.literal("text_not_found"),
    index,
    expect: z.string(),
    closest: z.nullable(TextMissSchema),
    notSearched: index,
    deck: opt(
      z.strictObject({
        slide: z.nullable(z.number().int().min(1)),
        closest: z.array(TextMatchSchema),
      }),
    ),
  }),
  z.strictObject({
    code: z.literal("text_matches_several"),
    index,
    expect: z.string(),
    candidates: z.array(TextCandidateSchema),
    deck: opt(
      z.strictObject({
        slide: z.nullable(z.number().int().min(1)),
        matches: z.array(TextMatchSchema),
      }),
    ),
  }),
  z.strictObject({
    code: z.literal("stale_target"),
    anchor: AnchorIdSchema,
    base: DraftRevSchema,
    current: DraftRevSchema,
    textNow: z.string(),
    matchNow: opt(z.string()),
    by: z.union([
      z.strictObject({ kind: z.literal("your_op"), op: OpIdSchema }),
      z.strictObject({ kind: z.literal("person"), actor: ToolActorSchema }),
    ]),
  }),
  z.strictObject({ code: z.literal("no_change"), index, why: NoChangeWhySchema }),
  z.strictObject({
    code: z.literal("protected_part"),
    anchor: AnchorIdSchema,
    part: ProtectedPartSchema,
  }),
  z.strictObject({
    code: z.literal("read_only_scope"),
    anchor: AnchorIdSchema,
    scope: StoryScopeSchema,
  }),
  z.strictObject({
    code: z.literal("opaque_target"),
    anchor: AnchorIdSchema,
    construct: ConstructIdSchema,
  }),
  z.strictObject({
    code: z.literal("would_drop_atom"),
    anchor: AnchorIdSchema,
    atoms: z.array(z.string()),
    how: z.enum(["missing", "reordered", "added"]),
  }),
  z.strictObject({
    code: z.literal("overlaps_foreign_revision"),
    anchor: AnchorIdSchema,
    revision: PendingChangeSchema,
  }),
  z.strictObject({
    code: z.literal("unsafe_revision_shape"),
    anchor: z.nullable(AnchorIdSchema),
    shape: RevisionShapeSchema,
    rev: opt(RevisionKeySchema),
  }),
  z.strictObject({
    code: z.literal("markup_in_text"),
    index,
    found: z.enum(["anchor", "atom_token", "xml", "search_mark"]),
    at: index,
  }),
  z.strictObject({
    code: z.literal("batch_overlap"),
    first: index,
    second: index,
    anchor: AnchorIdSchema,
    cover: opt(z.string()),
  }),
  z.strictObject({
    code: z.literal("revert_blocked"),
    op: OpIdSchema,
    dependents: z.array(OpIdSchema),
  }),
  z.strictObject({
    code: z.literal("reapply_displaced"),
    anchor: AnyTargetSchema,
    displaced: DisplacedOpSchema,
  }),
  z.strictObject({
    code: z.literal("unsupported_in_v1"),
    capability: CapabilitySchema,
    anchor: z.nullable(AnchorIdSchema),
    at: opt(z.string()),
  }),
  z.strictObject({ code: z.literal("invalid_input"), issues: z.array(InputIssueSchema) }),
  z.strictObject({
    code: z.literal("limit_exceeded"),
    limit: LimitKindSchema,
    max: index,
    got: index,
  }),
  z.strictObject({
    code: z.literal("turn_closed"),
    closedBy: z.union([z.literal("end_of_turn"), CallIdSchema]),
  }),
  z.strictObject({
    code: z.literal("own_revision"),
    revisions: z.array(RevisionKeySchema),
    ops: z.array(OpIdSchema),
  }),
  z.strictObject({
    code: z.literal("revision_not_found"),
    key: z.string(),
    candidates: z.array(RevisionCandidateSchema),
  }),
  z.strictObject({
    code: z.literal("core_fault"),
    guard: z.enum(["effect_mismatch", "post_write_check"]),
    id: z.string(),
    reads: opt(z.string()),
  }),
  z.strictObject({
    code: z.literal("comment_not_found"),
    anchor: AnchorIdSchema,
    comment: z.string(),
    listed: z.array(ListedCommentSchema),
  }),
  z.strictObject({
    code: z.literal("style_not_found"),
    style: z.string(),
    type: z.enum(["paragraph", "character", "table"]),
    latent: z.boolean(),
    candidates: z.array(StyleCandidateSchema),
  }),
  z.strictObject({
    code: z.literal("slot_not_found"),
    name: z.string(),
    candidates: z.array(SlotCandidateSchema),
  }),
  z.strictObject({
    code: z.literal("contents_refused"),
    anchor: AnchorIdSchema,
    why: z.enum(["place", "no_heading", "no_caption", "listed"]),
    list: z.nullable(AnchorIdSchema),
    left: z.nullable(z.string()),
    lines: z.array(AnchorIdSchema),
    labels: z.array(z.string()),
  }),
]);
export const RefusalReasonSchema: Schema<RefusalReason> = z.union([
  WordReasonSchema,
  SheetRefusalSchema,
  DeckRefusalSchema,
  PdfRefusalSchema,
  CreateRefusalSchema,
]);
