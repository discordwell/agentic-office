// The sidecar store seam. ao's host implements it on disk (host/src/sidecar.ts).
import { z } from "zod";
import {
  ToolActorSchema,
  CallIdSchema,
  ToolNameSchema,
  UnknownCauseSchema,
  type Schema,
  type ToolName,
  type Unknown,
} from "@agentic-office/tools";
import type {
  ToolActor,
  AnchorEntry,
  AnchorId,
  AnchorMap,
  AnyAnchorEntry,
  CallId,
  DraftRev,
  FileId,
  IdempotencyKey,
  ProposalId,
  SessionId,
  TurnId,
  TurnStamp,
  VersionId,
} from "@agentic-office/types";
import type { TurnStatement, TurnTerminal } from "./checks.ts";
import { TurnClaimSchema, type TurnClaim } from "./claim.ts";
import { RefusalCodeSchema, type RefusalCode } from "./codes.ts";
import { DisplacedOpSchema, type DisplacedOp } from "./ledger.ts";
import { OpBatchSchema, ProposalEntrySchema, type OpBatch, type ProposalEntry } from "./ops.ts";
import { AppliedSchema, type Applied } from "./receipt.ts";
import { AnchorIdSchema, VersionIdSchema } from "./schemas.ts";

/**
 * Where a session's last closed turn left one document: the next turn's draft numbers go on from `draft`, so the base
 * a result named still works. `version` holds draft `draft`'s content.
 */
export interface CarriedDraft {
  readonly draft: DraftRev;
  readonly version: VersionId;
}

const isWordEntry = (e: AnyAnchorEntry): e is AnchorEntry =>
  e.format === undefined || e.format === "docx";

/** A version's stored map as Word's when every entry is Word's; a deck's or a PDF's map is not. */
export function wordAnchorMap(map: AnchorMap<AnyAnchorEntry> | undefined): AnchorMap | undefined {
  return map !== undefined && map.entries.every(isWordEntry)
    ? { entries: map.entries.filter(isWordEntry), retired: map.retired }
    : undefined;
}

export interface DocSidecarStore {
  /** Where this session's last closed turn left `file`; undefined before its first. */
  carried(session: SessionId, file: FileId): Promise<CarriedDraft | undefined>;
  carry(session: SessionId, file: FileId, at: CarriedDraft): Promise<void>;
  /** A version's anchors, of any format: a Word reader narrows them with wordAnchorMap. */
  anchorMap(version: VersionId): Promise<AnchorMap<AnyAnchorEntry> | undefined>;
  putAnchorMap(version: VersionId, map: AnchorMap<AnyAnchorEntry>): Promise<void>;
  /** The anchors of the last version this store knew of the file, for a version it holds none of: another program's. */
  lastAnchors?(): Promise<AnchorMap<AnyAnchorEntry> | undefined>;
  /**
   * Unique per document: the date moves to the next second no turn of this store used and `held` lacks, the dates the
   * file's own changes by the author carry.
   */
  allocateStamp(
    file: FileId,
    author: string,
    startedAt: Date,
    held?: readonly string[],
  ): Promise<TurnStamp>;
  openProposal(
    session: SessionId,
    turn: TurnId,
    file: FileId,
    base: VersionId,
    stamp: TurnStamp,
  ): Promise<ProposalId>;
  /** Written before the call returns. */
  appendJournal(proposal: ProposalId, entry: JournalEntry): Promise<void>;
  journal(proposal: ProposalId): Promise<readonly JournalEntry[]>;
  receiptByKey(key: IdempotencyKey): Promise<Applied | undefined>;
  /** A turn a write reopened after its closing call closes again: the last statement is the turn's record. */
  closeTurn(
    turn: TurnId,
    terminal: TurnTerminal,
    statement: TurnStatement,
  ): Promise<"closed" | "already_closed">;
}

export type JournalEntry =
  | {
      readonly kind: "applied";
      readonly batch: OpBatch;
      readonly receipt: Applied;
      readonly entries: readonly ProposalEntry[];
    }
  | {
      readonly kind: "refused";
      readonly call: CallId;
      readonly tool: ToolName;
      readonly reason: RefusalCode;
      readonly anchor: AnchorId | null;
      readonly asked: string;
    }
  | {
      readonly kind: "rebased";
      readonly onto: VersionId;
      readonly by: ToolActor;
      readonly displaced: readonly DisplacedOp[];
    }
  | { readonly kind: "client_unknown"; readonly call: CallId; readonly cause: Unknown["cause"] }
  | {
      readonly kind: "claim";
      readonly call: CallId;
      readonly claim: TurnClaim | null;
      readonly result: "accepted" | "mismatch" | "failed_checks" | "invalid";
    };

export const JournalEntrySchema: Schema<JournalEntry> = z.union([
  z.strictObject({
    kind: z.literal("applied"),
    batch: OpBatchSchema,
    receipt: AppliedSchema,
    entries: z.array(ProposalEntrySchema),
  }),
  z.strictObject({
    kind: z.literal("refused"),
    call: CallIdSchema,
    tool: ToolNameSchema,
    reason: RefusalCodeSchema,
    anchor: z.nullable(AnchorIdSchema),
    asked: z.string(),
  }),
  z.strictObject({
    kind: z.literal("rebased"),
    onto: VersionIdSchema,
    by: ToolActorSchema,
    displaced: z.array(DisplacedOpSchema),
  }),
  z.strictObject({
    kind: z.literal("client_unknown"),
    call: CallIdSchema,
    cause: UnknownCauseSchema,
  }),
  z.strictObject({
    kind: z.literal("claim"),
    call: CallIdSchema,
    claim: z.nullable(TurnClaimSchema),
    result: z.enum(["accepted", "mismatch", "failed_checks", "invalid"]),
  }),
]);
