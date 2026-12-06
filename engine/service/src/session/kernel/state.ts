// What the turn kernel holds for one turn: one draft per document it touched, the calls it saw, the claims, and how
// the turn closed. The ledger every result carries is computed from this, so the receipts and the journal cannot
// disagree. Nothing here knows a format: each draft's state is its FormatCore's.
import type {
  ClaimedChangeByText,
  ClaimMismatch,
  DisplacedOp,
  DocFormat,
  DocSessionDeps,
  DraftHistory,
  FormatCore,
  FormatEntry,
  InputIssue,
  OpenRefusal,
  PersonChangeNote,
  ReceiptNote,
  TurnClaim,
  TurnLedger,
  TurnStatement,
} from "@agentic-office/contracts";
import type {
  CallId,
  ChangeMode,
  DraftRev,
  FileId,
  IdempotencyKey,
  ProposalId,
  SessionId,
  ToolActor,
  TurnId,
  TurnStamp,
  VersionId,
} from "@agentic-office/types";

/** One format's types, so each kernel function names one parameter. */
export interface Parts {
  readonly state: unknown;
  readonly batch: unknown;
  readonly target: string;
  readonly format: DocFormat;
}
export type CoreOf<X extends Parts> = FormatCore<X["state"], X["batch"], X["target"], X["format"]>;

/**
 * A refused write call, and what closes it: a later applied call of its tool, of the tool it named or
 * of a corrected call's tool, on one of its closers.
 */
export interface RefusalRecord {
  readonly open: OpenRefusal;
  readonly closers: ReadonlySet<string>;
  readonly tools: ReadonlySet<string>;
  closed: boolean;
}

/** One document's draft. It is the DraftView a format reads. */
export interface Draft<X extends Parts> {
  /** The core of the document's format, which alone reads and writes this draft. */
  readonly core: CoreOf<X>;
  readonly file: FileId;
  readonly name: string;
  readonly mode: ChangeMode;
  readonly proposal: ProposalId;
  readonly stamp: TurnStamp;
  readonly actor: ToolActor;
  /** The version the proposal is applied to; a person's newer version replaces it (rebase). */
  baseVersion: VersionId;
  /**
   * The version this turn's own close committed, its bytes, and how many entries it holds: the head is then the
   * turn's own, and a write after the closing call goes on over it. null before a close commits.
   */
  committed: {
    readonly version: VersionId;
    readonly bytes: Uint8Array;
    readonly entries: number;
  } | null;
  base: X["state"];
  state: X["state"];
  draft: DraftRev;
  /** The draft this turn opened the document at; numbers go on across turns, and history starts here. */
  opened: DraftRev;
  nextOp: number;
  entries: FormatEntry<X["format"]>[];
  readonly history: DraftHistory<X["target"]>[];
  readonly changedSinceBase: PersonChangeNote[];
  readonly displaced: DisplacedOp[];
  readonly refusals: RefusalRecord[];
}

export interface CallSeen {
  readonly seq: number;
  readonly tool: string;
  readonly file: FileId | null;
  /** A write's idempotency key, or for a write refused before it had one, its tool and raw input. */
  readonly key: IdempotencyKey | string | null;
}

export interface Attempt {
  readonly call: CallId;
  readonly accepted: boolean;
  readonly mismatches: readonly ClaimMismatch[];
  /** null: parseClaim refused the input, for the issues in `invalid`. */
  readonly outcome: TurnClaim["outcome"] | null;
  readonly invalid: readonly InputIssue[];
  /** The claim as parsed, which a repair's fix starts from; null with outcome null. */
  readonly claim: TurnClaim | null;
  /** T2: the claim's changes that named their block by text, which TurnClaim does not hold. */
  readonly byText: readonly ClaimedChangeByText[];
}

/** T2: a finish answered "not judged", which used no attempt, with the claim it carried. */
export interface Unjudged {
  readonly call: CallId;
  /** The open refused writes it named. */
  readonly open: readonly CallId[];
  readonly claim: TurnClaim;
  readonly byText: readonly ClaimedChangeByText[];
}

export interface KernelState<X extends Parts> {
  readonly deps: DocSessionDeps;
  /** One core per format the session serves, the first for a call that names no document of another. */
  readonly cores: readonly CoreOf<X>[];
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly actor: ToolActor;
  readonly docs: Map<FileId, Draft<X>>;
  /** The files doc.create made this turn: their drafts are direct, whatever the policy's mode. */
  readonly made: Set<FileId>;
  list: readonly { readonly file: FileId; readonly name: string }[] | null;
  readonly calls: Map<CallId, CallSeen>;
  readonly unknown: { readonly call: CallId; readonly seq: number }[];
  seq: number;
  readonly attempts: Attempt[];
  /** T2: the finishes answered "not judged" this turn, in order. */
  readonly unjudged: Unjudged[];
  /** A whole-document search found zero hits and listed nothing as not searched. */
  searchedAbsent: boolean;
  /** The end-of-turn check sent problems back once. */
  repairRound: boolean;
  /** by: the model's closing call, which a later write reopens; "end_of_turn" for every close of the host's. */
  closed: { readonly statement: TurnStatement; readonly by: CallId | "end_of_turn" } | null;
  /** A write landed after the closing call and no claim came since: the last claim covers less than the drafts. */
  reopened: boolean;
  /** Every version this turn's closes committed: the last statement names each. */
  readonly commits: VersionId[];
}

/** Calls the client reported as UNKNOWN that no later call with the same key resolved, for one document. */
function unresolved<X extends Parts>(s: KernelState<X>, file: FileId | null): CallId[] {
  return s.unknown
    .filter((u) => {
      const seen = s.calls.get(u.call);
      if (seen === undefined) return true;
      // A read changes nothing, so its lost answer leaves nothing to resolve.
      if (!s.cores.some((c) => c.writes.includes(seen.tool))) return false;
      if (seen.file !== null && file !== null && seen.file !== file) return false;
      return ![...s.calls.values()].some((c) => c.key === seen.key && c.seq > seen.seq);
    })
    .map((u) => u.call);
}

export function ledgerOf<X extends Parts>(s: KernelState<X>, doc: Draft<X> | null): TurnLedger {
  const unknownCalls = unresolved(s, doc?.file ?? null);
  if (doc === null)
    return {
      draft: 0 as DraftRev,
      landed: 0,
      reverted: 0,
      displaced: [],
      openRefusals: [],
      unknownCalls,
    };
  return {
    draft: doc.draft,
    landed: doc.entries.filter((e) => e.state === "live").length,
    reverted: doc.entries.filter((e) => e.state === "reverted").length,
    displaced: [...doc.displaced],
    openRefusals: doc.refusals.filter((r) => !r.closed).map((r) => r.open),
    unknownCalls,
  };
}

const isOlderBase = (n: unknown): n is Extract<ReceiptNote, { note: "older_base_accepted" }> =>
  typeof n === "object" && n !== null && "note" in n && n.note === "older_base_accepted";

/** An older base below the draft this turn opened at is an earlier turn's, whose history this turn does not hold. */
export function fromEarlierTurn<N>(doc: { readonly opened: DraftRev }, notes: readonly N[]): N[] {
  return notes.map((n) =>
    isOlderBase(n) && n.given < doc.opened ? { ...n, turnStart: doc.opened } : n,
  );
}

/** Closes each open refusal a call of this tool now applied closes, on these targets or ops. */
export function closeRefusals<X extends Parts>(
  doc: Draft<X>,
  tool: string,
  targets: readonly string[],
): void {
  for (const r of doc.refusals)
    if (!r.closed && r.tools.has(tool) && targets.some((t) => r.closers.has(t))) r.closed = true;
}
