// What a batch did, and FormatCore, the seam each format implements.
import type { CorrectedCall } from "@agentic-office/tools";
import type {
  AnchorId,
  BlockKind,
  CallId,
  ChangeMode,
  DocOp,
  DraftRev,
  FileId,
  IdempotencyKey,
  OpId,
  PartName,
  ProposalId,
  RevisionKey,
  ToolActor,
  TurnStamp,
  VersionId,
  StoryScope,
} from "@agentic-office/types";
import type { ChangeCard } from "./change-card.ts";
import type { DeckFormatRow } from "./deck/format.ts";
import type { DeckSource } from "./deck/ops.ts";
import type { PdfFormatRow, PdfSource } from "./pdf/format.ts";
import type { CheckResult, ClaimMismatch } from "./checks.ts";
import type { NetChange } from "./built.ts";
import type { TurnClaim } from "./claim.ts";
import type { ConstructKind } from "./construct-checks.ts";
import type {
  ApplyContext,
  CheckContext,
  DocState,
  FormatStatements,
  OpenLimits,
  PackageRefusal,
} from "./core.ts";
import type { DraftHistory } from "./draft-history.ts";
import type { ParaSetEffect } from "./para-facts.ts";
import type { DisplacedOp, TurnLedger } from "./ledger.ts";
import type { ProposalEntry } from "./ops.ts";
import type { Mark, PersonChangeNote } from "./projection.ts";
import type { Applied, AppliedEnvelope, FormatWhat } from "./receipt.ts";
import type { ReceiptNote } from "./receipt-notes.ts";
import type { InputIssue } from "./refusal-fields.ts";
import type { RefusalReason } from "./refusal.ts";
import type { SheetCard } from "./sheet/card.ts";
import type { DraftCoordinates } from "./sheet/coordinates.ts";
import type { CellInput } from "./sheet/model-values.ts";
import type { SheetProposalEntry, SheetSource } from "./sheet/ops.ts";
import type { SheetApplied, SheetEffect } from "./sheet/receipt.ts";
import type { SheetReceiptNote } from "./sheet/receipt-notes.ts";
import type { ClaimedChangeByText } from "./tools/arm-inputs.ts";

export interface OpEffect {
  readonly changed: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly before: string;
    readonly after: string;
  }[];
  /** A new block follows afterAnchor, or with `firstIn` goes first into that block (a table's first row, a row's
   * first cell, a cell's first paragraph). kind: what it is, a paragraph when absent. */
  readonly inserted: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly afterAnchor: AnchorId | null;
    readonly text: string;
    readonly kind?: BlockKind;
    readonly firstIn?: AnchorId;
    /** A new note's block: with afterAnchor null, it goes last in this story. */
    readonly into?: "fn" | "en";
    /** With afterAnchor null: the story it goes first in, where that is not the body. */
    readonly story?: StoryScope;
    /** The block is the file's own, moved here with every block under it, each keeping its anchor. */
    readonly moved?: true;
    /** It is a copy of one of the file's, as wide as that is. */
    readonly copied?: true;
  }[];
  readonly deleted: readonly {
    readonly op: OpId;
    readonly anchor: AnchorId;
    readonly text: string;
  }[];
  readonly revisions: readonly RevisionKey[];
  /** Tables, rows and cells an op gave a new shape; `widths`: a table whose column widths it set. */
  readonly reshaped?: readonly Readonly<{ op: OpId; anchor: AnchorId; widths?: true }>[];
  /** The comment writes, which are not revisions. */
  readonly comments: readonly CommentEffect[];
  /** The format writes: each block keeps its text, and shows what the format declares. */
  readonly formatted: readonly FormatEffect[];
  /** The construct writes: links, controls and entries are not revisions; notes and fills are. */
  readonly constructs: readonly ConstructEffect[];
  /** The stories a write made as copies of others: a header or footer a section took as its own. */
  readonly copied?: readonly StoryCopy[];
  /** The stories a write made new: a header or footer a section was given where it had none (set_section make). */
  readonly made?: readonly StoryMade[];
  /** The section breaks that went from the paragraph that held them to new blocks put after its words. */
  readonly breaks?: readonly BreakTaken[];
  /** The parts whose bytes changed. */
  readonly parts: readonly PartName[];
}
/** A section break's `mark`, now held by the new paragraph `to`, or, `alone`, by one with no words after block `to`. */
export interface BreakTaken {
  readonly op: OpId;
  readonly mark: AnchorId;
  readonly to: AnchorId;
  readonly alone: boolean;
}
/** A new part whose story is one empty paragraph, `anchor` its anchor; its scope follows from the part, as a copy's. */
export interface StoryMade {
  readonly op: OpId;
  readonly part: PartName;
  readonly anchor: AnchorId;
}
/**
 * A new part whose story copies another's, block for block and path for path: `from` names the source's blocks in
 * reading order, `anchors` the copy's, one for each. Its scope follows from the part (anchors/inherit.ts), since
 * header and footer stories are numbered by the section that first names them.
 */
export interface StoryCopy {
  readonly op: OpId;
  readonly part: PartName;
  readonly from: readonly AnchorId[];
  readonly anchors: readonly AnchorId[];
}
/**
 * One format write on a block, with what the effect guard finds there after it. `style`: the style name shown.
 * `list`: the list and level, null when the paragraph left its list. `span`: a run format's part of the block's match
 * text; `marks`: each mark set true shows on every text token in it, and each set false on none.
 */
export interface FormatEffect {
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly what: FormatWhat;
  readonly text: string;
  readonly style?: string;
  readonly list?: { readonly listId: number; readonly level: number } | null;
  readonly span?: { readonly from: number; readonly to: number };
  readonly marks?: Readonly<Partial<Record<Mark, boolean>>>;
  /** A paragraph format's values, in twentieths of a point and 240ths of a line; `toStyle`: they are its style's. */
  readonly paragraph?: ParaSetEffect;
}
/**
 * One construct write. `on`: the block it is on, null for an entry. `before` and `after`: a link's target, a
 * control's tag, an entry's value, a fill's name and value, a note's kind; null for none.
 */
export interface ConstructEffect {
  readonly op: OpId;
  readonly kind: ConstructKind;
  readonly on: AnchorId | null;
  /** An entry's namespace and key, joined by a space; a fill's name; "" otherwise. */
  readonly key: string;
  readonly before: string | null;
  readonly after: string | null;
}
/**
 * One comment write. `on`: the block the thread is listed under. `id`: the comment's w:id, the thread's first for a
 * resolve or a reopening, and the first of what goes for a delete. `block`: the comments-story paragraph of a new or a
 * reworded comment. `gone`: those a delete or a rewording takes, whose anchors retire.
 */
export interface CommentEffect {
  readonly op: OpId;
  readonly action: "add" | "reply" | "resolve" | "reopen" | "reword" | "delete";
  readonly on: AnchorId;
  readonly id: string;
  readonly block: AnchorId | null;
  readonly text: string;
  readonly gone?: readonly AnchorId[];
}
export type ApplyOutcome =
  | {
      readonly ok: true;
      readonly next: DocState;
      readonly effect: OpEffect;
      readonly notes: readonly ReceiptNote[];
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };
export interface EffectDiff {
  readonly anchor: AnchorId | null;
  readonly what:
    | "changed_text_differs"
    | "untouched_block_differs"
    | "block_missing"
    | "block_unexpected"
    | "anchor_moved"
    | "table_widths";
  readonly detail: string;
}

/** A format the turn kernel serves. */
export type DocFormat = "docx" | "xlsx" | "pptx" | "pdf";
/** One row per format, Word's under Word's names. An alias below gives F's row, or every row's. */
export interface FormatTypes {
  readonly docx: {
    readonly effect: OpEffect;
    readonly diff: EffectDiff;
    readonly applied: Applied;
    readonly note: ReceiptNote;
    readonly card: ChangeCard;
    readonly entry: ProposalEntry;
    readonly checks: CheckContext;
  };
  readonly xlsx: {
    readonly effect: SheetEffect;
    readonly diff: SheetEffectDiff;
    readonly applied: SheetApplied;
    readonly note: SheetReceiptNote;
    readonly card: SheetCard;
    readonly entry: SheetProposalEntry;
    readonly checks: SheetCheckContext;
  };
  readonly pptx: DeckFormatRow;
  readonly pdf: PdfFormatRow;
}
type Row<F extends DocFormat, K extends keyof FormatTypes["docx"]> = FormatTypes[F][K];
export type CoreEffect<F extends DocFormat = DocFormat> = Row<F, "effect">;
export type FormatApplied<F extends DocFormat = DocFormat> = Row<F, "applied">;
export type FormatNote<F extends DocFormat = DocFormat> = Row<F, "note">;
export type FormatCard<F extends DocFormat = DocFormat> = Row<F, "card">;
export type FormatEntry<F extends DocFormat = DocFormat> = Row<F, "entry">;
/** ProposalEntry.source in every format: a DocOp, or a workbook's, a deck's or a PDF's op with its own base. */
export type ProposalSource = DocOp | SheetSource | DeckSource | PdfSource;
/** What a workbook's effect guard finds. Any refuses the batch with core_fault. */
export interface SheetEffectDiff {
  readonly at: string | null;
  readonly what:
    | "declared_cell_differs"
    | "untouched_cell_differs"
    | "value_unexplained"
    | "value_not_engine"
    | "part_outside_effect"
    | "layout_differs"
    | "chart_differs"
    | "table_differs"
    | "note_differs";
  readonly detail: string;
}
/** A workbook's turn-end context: the cells the receipts name, the parts written, and the coordinate history. */
export interface SheetCheckContext {
  readonly limits: OpenLimits;
  readonly declared: readonly { readonly at: string; readonly input: CellInput }[];
  readonly parts: readonly PartName[];
  readonly history: readonly DraftCoordinates[];
}

/** One document's draft as the turn kernel holds it, which a format's members read and never change. */
export interface DraftView<State, Target, F extends DocFormat = DocFormat> {
  readonly file: FileId;
  readonly name: string;
  readonly mode: ChangeMode;
  readonly stamp: TurnStamp;
  readonly actor: ToolActor;
  readonly base: State;
  readonly state: State;
  readonly draft: DraftRev;
  readonly nextOp: number;
  readonly entries: readonly FormatEntry<F>[];
  readonly history: readonly DraftHistory<Target>[];
  readonly displaced: readonly DisplacedOp[];
  readonly changedSinceBase: readonly PersonChangeNote[];
}
export type Parsed<Batch, F extends DocFormat = DocFormat> =
  | { readonly ok: true; readonly batch: Batch; readonly notes: readonly FormatNote<F>[] }
  | { readonly ok: false; readonly reason: RefusalReason };
export type Opened<State> =
  | { readonly ok: true; readonly state: State }
  | { readonly ok: false; readonly refusal: PackageRefusal };
export type WireParsed<F extends DocFormat = DocFormat> =
  | {
      readonly ok: true;
      readonly value: { readonly doc?: string } & Readonly<Record<string, unknown>>;
      readonly notes: readonly FormatNote<F>[];
    }
  | { readonly ok: false; readonly issues: readonly InputIssue[] };
/** The shared ApplyOutcome in any format, with the proposal entry of each operation the batch holds. */
export type FormatApply<State, F extends DocFormat = DocFormat> =
  | {
      readonly ok: true;
      readonly next: State;
      readonly effect: CoreEffect<F>;
      readonly notes: readonly FormatNote<F>[];
      readonly entries: readonly FormatEntry<F>[];
    }
  | {
      readonly ok: false;
      readonly reason: RefusalReason;
      /** The operation refused, by its place in the batch. */
      readonly index: number | null;
      /** The refusals of that operation's further items, where the format names each. */
      readonly also?: readonly RefusalReason[] | undefined;
    };
/** A write that passed the guard, as the format re-reads it from the reopened draft. */
export interface Landing<State, Target, F extends DocFormat = DocFormat> {
  /** The reopened draft, with whatever the format keeps of what the receipts declared. */
  readonly state: State;
  /** The new draft's history entry, which the kernel numbers: the targets it changed, a workbook's shifts. */
  readonly history: Omit<DraftHistory<Target>, "draft">;
  readonly notes: readonly FormatNote<F>[];
  /** Called once the kernel has moved the draft, so the envelope holds the ledger after this write. */
  receipt(envelope: AppliedEnvelope<FormatNote<F>>): FormatApplied<F>;
}
/** A revert's replay of the base with the live operations left, reopened and read back as written. */
export type ReplayResult<State, F extends DocFormat = DocFormat> =
  | { readonly ok: true; readonly state: State; readonly entries: readonly FormatEntry<F>[] }
  /** These live operations no longer apply: revert_blocked. */
  | { readonly ok: false; readonly failed: readonly OpId[] }
  /** The replayed draft does not reopen as written: core_fault. */
  | { readonly ok: false; readonly fault: string };
/** A person's newer version with the proposal's live operations moved onto it. */
export interface Rebased<State, Target, F extends DocFormat = DocFormat> {
  readonly state: State;
  readonly entries: readonly FormatEntry<F>[];
  readonly displaced: readonly DisplacedOp[];
  /** What the person changed, as PersonChangeNote lists it. */
  readonly blocks: PersonChangeNote["blocks"];
  /** The rebased draft's history entry: the person's targets for the older-base rule, and their shifts. */
  readonly history: Omit<DraftHistory<Target>, "draft">;
}
/** What a refusal opens in the ledger, and the one corrected call when there is one. */
export interface RefusalFacts {
  readonly corrected: CorrectedCall | null;
  readonly anchor: AnchorId | null;
  /** What a later applied call of the same tool, or of one in `tools` (a deck's named and corrected tools), targets. */
  readonly closers: readonly string[];
  readonly tools?: readonly string[];
  readonly asked: string;
}
/** A parsed claim, with each draft of the turn and its ledger, for the format to judge. */
export interface ClaimJudging<State, Target, F extends DocFormat = DocFormat> {
  readonly claim: TurnClaim;
  /** T2: the claim's changes that name no target, each by what it holds now. */
  readonly byText: readonly ClaimedChangeByText[];
  readonly drafts: readonly {
    readonly view: DraftView<State, Target, F>;
    readonly ledger: TurnLedger;
  }[];
  /** A whole-document search found zero hits and listed nothing as not searched. */
  readonly searchedAbsent: boolean;
  /** T2: the write calls since the turn's last judged finish; a workbook claim may name cells at their bases. */
  readonly writesSince: readonly CallId[];
}
/**
 * The seam between the turn kernel and a format. The kernel holds the calls, the keys, the drafts, the ledger, the
 * claim's attempts and the close; a format holds its package, its operations, each draft's history entry, and what
 * its receipts, checks and claims check say. `resolve` is the base rule; a workbook's maps each target forward.
 * `open`, `reopen`, `apply`, `verify`, `rebase` and `check` are asynchronous in every format, because a workbook
 * recalculates and a PDF's run in workers.
 */
export interface FormatCore<State, Batch, Target extends string, F extends DocFormat = DocFormat> {
  readonly format: F;
  /** The write tools whose refusals open in the ledger, and whose lost answers stay unknown until resent. */
  readonly writes: readonly string[];
  /** The end-of-turn check's checked and not-checked lines. */
  readonly covers: { readonly checked: readonly string[]; readonly notChecked: readonly string[] };
  /** A version the door holds, with the identities the format keeps for it. */
  open(bytes: Uint8Array, version: VersionId, limits: OpenLimits): Promise<Opened<State>>;
  save(state: State): Uint8Array;
  /** The dates the document's own tracked changes by `author` carry: a turn's stamp takes none of them. */
  heldDates?(state: State, author: string): readonly string[];
  /** The draft as the turn's save writes it, when the format changes it there; null: as it is (a workbook). */
  closing?(view: DraftView<State, Target, F>): State | null;
  /** The door committed `state` as `version`. */
  saved(version: VersionId, state: State): Promise<void>;
  /** The written draft saved and opened again, keeping its identities: what the effect guard reads. */
  reopen(next: State): Promise<Opened<State>>;
  /**
   * A write tool's raw input repaired and parsed by the wire schema of `file`'s arm; null: no document yet. Absent,
   * with `parse`, on a format that takes batches alone (Word).
   */
  wire?(tool: string, raw: unknown, file: () => Promise<FileId | null>): Promise<WireParsed<F>>;
  /** T2: doc.finish may go in the message of the writes it claims, by the arm switches of `file`'s format. */
  finishWithWrites(file: FileId | null): boolean;
  /** A parsed input as a batch against this draft. */
  parse?(
    tool: string,
    input: Readonly<Record<string, unknown>>,
    view: DraftView<State, Target, F>,
  ): Parsed<Batch, F>;
  key(proposal: ProposalId, batch: Batch): IdempotencyKey;
  /** The tool a typed batch is sent as, for its refusal's corrected call. */
  toolOf(batch: Batch): `${string}.${string}`;
  /** The operations it holds, which DocPolicy.maxOpsPerTurn counts. */
  size(batch: Batch): number;
  /** What the ledger's closing rule compares. */
  targets(batch: Batch): readonly Target[];
  /** The operations a revert names; null for any other batch. */
  reverts(batch: Batch): readonly OpId[] | null;
  resolve(view: DraftView<State, Target, F>, batch: Batch): Parsed<Batch, F>;
  /** A workbook recalculates here. `call` is the call each proposal entry names. */
  apply(
    view: DraftView<State, Target, F>,
    batch: Batch,
    ctx: ApplyContext,
    call: CallId,
  ): Promise<FormatApply<State, F>>;
  /** The effect guard: the first difference, as core_fault's id, or null. */
  verify(before: State, reopened: State, effect: CoreEffect<F>): Promise<string | null>;
  land(
    view: DraftView<State, Target, F>,
    after: State,
    batch: Batch,
    applied: FormatApply<State, F> & { readonly ok: true },
    ctx: ApplyContext,
  ): Landing<State, Target, F>;
  /** The base with the live operations but `reverting`. */
  replay(
    view: DraftView<State, Target, F>,
    reverting: readonly OpId[],
    ctx: ApplyContext,
  ): Promise<ReplayResult<State, F>>;
  /** A revert as op `op`, read back from its replayed draft. */
  reverted(view: DraftView<State, Target, F>, after: State, op: OpId): Landing<State, Target, F>;
  rebase(
    view: DraftView<State, Target, F>,
    theirs: State,
    by: ToolActor,
    ctx: ApplyContext,
  ): Promise<Rebased<State, Target, F>>;
  check(view: DraftView<State, Target, F>): Promise<readonly CheckResult[]>;
  /** Something to save: the draft differs from its base. */
  changed(view: DraftView<State, Target, F>): boolean;
  statement(view: DraftView<State, Target, F>, ledger: TurnLedger): FormatStatements[F];
  /** The claims check: each claimed target in the format's terms, a base's mapped forward, every draft. */
  claims(judging: ClaimJudging<State, Target, F>): readonly ClaimMismatch[];
  /** Notes on a claim the check accepted: a workbook's cells a range claim gave no value for. */
  claimNotes?(judging: ClaimJudging<State, Target, F>): readonly ReceiptNote[];
  /** Each target that differs from the base as a claim names it, what it holds now (null: gone) and what changed. */
  netChanges(view: DraftView<State, Target, F>): readonly NetChange[];
  /** What the format knows the draft leaves unverified: for the claim the drafts support and the built record. */
  unverified?(view: DraftView<State, Target, F>): readonly string[];
  /** What changed with the changes and is none of its own, for a built record: a list item renumbered. */
  alsoChanged?(view: DraftView<State, Target, F>): readonly string[];
  lineText?(view: DraftView<State, Target, F>, target: string): string | null;
  refusal(
    reason: RefusalReason,
    tool: `${string}.${string}`,
    input: Readonly<Record<string, unknown>>,
  ): RefusalFacts;
  /** Written before the call returns. */
  journal(
    proposal: ProposalId,
    applied: {
      readonly batch: Batch;
      readonly receipt: FormatApplied<F>;
      readonly entries: readonly FormatEntry<F>[];
    },
  ): Promise<void>;
  stored(key: IdempotencyKey): Promise<FormatApplied<F> | undefined>;
}
