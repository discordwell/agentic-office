// The types of the core's surface and of the session. The functions are @agentic-office/service's; the types live
// here so every package builds against one definition. None crosses a process.
import type { CorrectedCall, Unknown } from "@agentic-office/tools";
import type { RegexRunner } from "@agentic-office/tools/regex";
import type {
  ToolActor,
  AnchorId,
  AnchorMap,
  CallId,
  ChangeMode,
  Clock,
  DraftRev,
  Entropy,
  FileId,
  OpId,
  PartName,
  ProposalId,
  SessionId,
  StoryScope,
  TurnId,
  TurnStamp,
} from "@agentic-office/types";
import type { FileVersionDoor, VersionId, WriteProvenance } from "@agentic-office/files";
import type { DocArmSwitches } from "./arms.ts";
import type { ClosingMode } from "./built.ts";
import { CONTROL_DECK_TABLE, deckSwitchesOf, type DeckArmSwitches } from "./deck/arms.ts";
import type { DeckDocumentStatement } from "./deck/card.ts";
import type { DeckViewSwitches } from "./deck/projection.ts";
import type { FontMetricsSource, SessionAttachments, SlideRenderer } from "./deck/seams.ts";
import type { PdfArmSwitches } from "./pdf/arms.ts";
import type { PdfDocumentStatement } from "./pdf/card.ts";
import type { PdfEngine, SecondReader } from "./pdf/engines.ts";
import type { PdfViewSwitches } from "./pdf/projection.ts";
import type { OfficeConverter, RenderAsk, RenderDrawn } from "./render/index.ts";
import { CONTROL_SHEET_TABLE, sheetSwitchesOf, type SheetArmSwitches } from "./sheet/arms.ts";
import type { Calculator } from "./sheet/calc.ts";
import type { SheetDocumentStatement } from "./sheet/card.ts";
import type { SheetViewSwitches } from "./sheet/projection.ts";
import type { CheckReport, TurnStatement } from "./checks.ts";
import type { ConstructKind } from "./construct-checks.ts";
import type { FinishResult } from "./claim.ts";
import type { DisplacedOp } from "./ledger.ts";
import type { OpBatch, ProposalEntry, ReviewDecision } from "./ops.ts";
import type { PersonChangeNote, Projection } from "./projection.ts";
import type { Applied, Refused, WriteResult } from "./receipt.ts";
import type { ProtectedPart, RefusalReason } from "./refusal.ts";
import type { DocSidecarStore } from "./sidecar.ts";
import type { NewPage } from "./tools/create.ts";
import type { OutlineOutput, ReadOutput } from "./tools/outputs.ts";

declare const opaque: unique symbol;
/** The core's model. No field is public; only @agentic-office/service makes one. */
export interface OpenDocument {
  readonly [opaque]: "OpenDocument";
}
/** A deck's model. No field is public; only @agentic-office/service makes one. */
export interface OpenDeck {
  readonly [opaque]: "OpenDeck";
}
/** A PDF's model. No field is public; only @agentic-office/service makes one. */
export interface OpenPdf {
  readonly [opaque]: "OpenPdf";
}
export interface OpenLimits {
  readonly maxEntries: number;
  readonly maxPartBytes: number;
  readonly maxTotalBytes: number;
  readonly maxRatio: number;
}
export type PackageRefusal = {
  readonly reason:
    | "zip_malformed"
    | "zip64_unsupported"
    | "path_traversal"
    | "folder_entry"
    | "duplicate_part_name"
    | "too_large"
    | "ratio_exceeded"
    | "doctype_present"
    | "xml_malformed"
    | "missing_part"
    /** The main part is not of a kind the call accepts; `detail` names the type found. */
    | "unsupported_main_part"
    /** An OLE2 container with an EncryptionInfo stream. */
    | "encrypted"
    /** .xlsb, or an OLE2 file without EncryptionInfo, which is .xls. */
    | "binary_workbook"
    /** An OLE2 file with a PowerPoint Document stream, which is .ppt. */
    | "binary_presentation"
    /** A Strict deck: the reader maps no Strict namespaces, so it is refused, never misread. */
    | "strict_presentation";
  readonly detail: string;
};
export type OpenResult =
  | { readonly ok: true; readonly doc: OpenDocument }
  | { readonly ok: false; readonly refusal: PackageRefusal };
export interface DocState {
  readonly doc: OpenDocument;
  readonly anchors: AnchorMap;
}
export interface ViewContext {
  readonly file: FileId;
  readonly name: string;
  readonly draft: DraftRev;
  readonly mode: ChangeMode;
  readonly viewer: ToolActor;
  readonly policy: DocPolicy;
  readonly changedSinceBase: readonly PersonChangeNote[];
}
export interface ReadWindow {
  readonly section?: AnchorId;
  readonly from?: AnchorId;
  readonly scope: StoryScope;
  readonly limit: number;
  readonly budgetChars: number;
  /** Tables as grids (doc.read's `grid`). */
  readonly grid?: boolean;
}
export interface ApplyContext {
  /** The document written, for the policy's answers about it. Absent: the policy's answer for a document it does not name. */
  readonly file?: FileId;
  readonly actor: ToolActor;
  readonly mode: ChangeMode;
  readonly stamp: TurnStamp;
  readonly proposal: ProposalId;
  readonly firstOp: OpId;
  readonly policy: DocPolicy;
  readonly displaced: readonly DisplacedOp[];
  /** The draft the batch makes. A block it deletes retires its anchor in this draft (AnchorFate). */
  readonly draft: DraftRev;
  /**
   * The highest id the turn's base holds, which every new id is above (core/revisions/write/ids.ts): a revision an
   * earlier decision of the turn took out lends its id to none. Absent: the document's own highest alone.
   */
  readonly floor?: number;
  /** The bytes of the session's files that the batch's operations name as pictures (NewPicture, SetPicture). */
  readonly images?: ReadonlyMap<FileId, Uint8Array>;
}
/** A construct write the turn's live operations declare, which the checks take as a declared change. */
export interface DeclaredConstruct {
  readonly kind: ConstructKind;
  readonly on: AnchorId | null;
  readonly key: string;
}
/** A later live op no longer applies: revert_blocked. */
export type ReplayOutcome<State = DocState> =
  | { readonly ok: true; readonly state: State }
  | {
      readonly ok: false;
      readonly reason: Extract<RefusalReason, { readonly code: "revert_blocked" }>;
    };
export interface RebaseOutcome {
  readonly draft: DocState;
  readonly entries: readonly ProposalEntry[];
  readonly displaced: readonly DisplacedOp[];
}
export interface CheckContext {
  readonly mode: ChangeMode;
  readonly stamp: TurnStamp;
  /** The name the turn's new comments carry (DocPolicy.commentsBy). Absent: the stamp's. */
  readonly commentsBy?: string;
  readonly limits: OpenLimits;
  /** Each block the turn's receipts name, with the accepted text it holds now. */
  readonly declared: readonly DeclaredBlock[];
  /** The parts the turn's writes changed. */
  readonly parts: readonly PartName[];
  /** Other authors' revisions the turn's reviews decided, in the order decided. */
  readonly decisions: readonly ReviewDecision[];
  /** The turn's comment writes, which the checks take as declared changes, never as untracked ones. */
  readonly comments: readonly DeclaredComment[];
  /** The turn's construct writes: links, controls and entries are declared, not tracked. Absent: none. */
  readonly constructs?: readonly DeclaredConstruct[];
}
/** A comment write the turn's live operations declare. text: the comment's new words, "" where it gives it none. */
export interface DeclaredComment {
  readonly action: "add" | "reply" | "resolve" | "reopen" | "reword" | "delete";
  readonly on: AnchorId;
  readonly text: string;
}
/** text null: the receipts say the block was deleted. */
export interface DeclaredBlock {
  readonly anchor: AnchorId;
  readonly text: string | null;
}
export interface DocPolicy {
  modeOf(doc: FileId): ChangeMode;
  protectedParts(doc: FileId): readonly ProtectedPart[];
  /** The arm's switches; CONTROL_SWITCHES when no arm is set. */
  docArm(doc: FileId): DocArmSwitches;
  /** A workbook's view: the arm's [domain.sheet] table; CONTROL_SHEET_VIEW when no arm is set. */
  sheetView(doc: FileId): SheetViewSwitches;
  /** A workbook's write switches; CONTROL_SHEET_ARM when no arm is set. */
  sheetArm(doc: FileId): SheetArmSwitches;
  /** A deck's view: the arm's [domain.deck] table; CONTROL_DECK_VIEW when no arm is set. */
  deckView(doc: FileId): DeckViewSwitches;
  /** A deck's write switches; CONTROL_DECK_ARM when no arm is set. */
  deckArm(doc: FileId): DeckArmSwitches;
  /** A PDF's view: the arm's [domain.pdf] table; CONTROL_PDF_VIEW when no arm is set. */
  pdfView(doc: FileId): PdfViewSwitches;
  /** A PDF's write switches; CONTROL_PDF_ARM when no arm is set. */
  pdfArm(doc: FileId): PdfArmSwitches;
  readonly maxOpsPerTurn: number;
  /** A new Word file's page size. Absent: Letter. */
  readonly newPage?: NewPage;
  /** How a turn closes, in every format and the folder (built.ts). Absent: "stated"; a host may set its arm's. */
  readonly closing?: ClosingMode;
  /**
   * The session's new texts are a folder's, whose own notation its host reads: «», anchors and tags in them are the
   * document's words, not markup pasted from a result. Absent: false.
   */
  readonly literalText?: boolean;
  /**
   * The lists of the file the document was made like, the one its paragraphs used most first: a new list of a kind
   * takes the first of that kind, for the document's body starts with no list to go by. Absent: none.
   */
  readonly ownLists?: readonly OwnList[];
  /**
   * The table that looks as most tables of the file the document was made like do, its words left out, alone in a main
   * part's markup: the document's first table takes its look (core/starters/like-table.ts). Absent: none.
   */
  readonly ownTable?: string;
  /** A new table looks as its lines say alone, with no bold header or total row of ao's: it stands for one read from a PDF. */
  readonly tablesAsTyped?: true;
  /**
   * A line that takes a heading style the file defines leaves that style as it is. Absent: the first lines to take one
   * that looks as Word draws it by itself give it their own colour and weight (ops/first-look.ts).
   */
  readonly stylesAsDefined?: true;
  /**
   * A workbook batch widens a column where text it wrote is cut off by a filled neighbour. Absent: true. The agentic
   * office's folder gives false: its receipt names the cells and the width that shows them, and the model decides.
   */
  readonly widenCutText?: boolean;
  /**
   * A workbook batch lays out nothing that its ops do not ask: a column is widened for a figure only where Excel does it
   * as the figure is typed, one with no width of its own or fitted to its figures, and a new sheet keeps Excel's page
   * set-up. Absent: false.
   */
  readonly onlyAskedLayout?: boolean;
  /**
   * Whose Excel a workbook's formulas are worked out for: the country, as "DE", by whose habits it reads and writes
   * numbers and days in words, and the day and time there as a serial, for TODAY and NOW. Left out, that of the United
   * States, by the engine's own clock.
   */
  readonly excelOf?: { readonly country: string | null; readonly now: number | null };
  /** A workbook's formulas that the file stores no value for, as a script leaves them, are worked out with a write. Absent: false. */
  readonly worksOutMissing?: boolean;
  /**
   * The filter buttons over just a list take the rows put or typed under its last one. Absent: false, as the agentic
   * office's folder names the buttons' cells on a line of their own, which a save changes.
   */
  readonly filterTakesRows?: boolean;
  /**
   * A formula whose answer fills several cells may be written, as Excel lays one out; absent: false, and it is refused
   * with the forms of one cell, as a model that writes one most often means those.
   */
  readonly writesSpills?: boolean;
  /**
   * A deletion takes a block content control whole and a section break on a line of its own. Absent: false, and both
   * are refused as kept as is. The agentic office's folder gives true: its lines show them to delete.
   */
  readonly dropBlocks?: boolean;
  /**
   * How long one evaluation of a workbook may run, given its standard deadline (CALC_DEADLINES): at open, after a
   * batch, and at the turn's check. Absent: the standard. A host whose command may wait minutes, as the agentic
   * office's save, gives the time it has left.
   */
  readonly calcDeadlineMs?: (standard: number) => number;
  /**
   * A workbook batch is a whole save: it writes any number of cells, and a format op lays its look onto what an
   * earlier op of the batch wrote to a cell. Absent: false, the typed tools' 5,000 cells a call, and a cell two
   * items write is invalid input.
   */
  readonly wholeSave?: boolean;
  /**
   * A deck's or a PDF's read gives every slide or page it is asked for, however many. Absent: false, and a read stops
   * at its budget and names the call that reads the rest. The agentic office's folder gives true: it lays out the whole.
   */
  readonly wholeRead?: boolean;
  /**
   * A deck's read gives every look flag. Absent: false, and a read carries the first few (LOOK_CAP). The agentic
   * office's folder gives true: it says the deck's own together, by how many there are.
   */
  readonly everyLook?: boolean;
  /** Nobody reads what the turn's close says of its files: it is not worked out. Absent: it is. */
  readonly unstated?: true;
  /**
   * A deck's write does what its ops ask and nothing beside: no row, column, box, caption, empty place or text scale
   * that no op names changes to suit it. Absent: they do, as an agent that sees no slide would have to ask for each.
   */
  readonly onlyAsked?: true;
  /**
   * The name a Word file's new comments and replies carry, its tracked changes carrying the actor's. Absent: the
   * actor's too. The agentic office's folder gives Word's own for nobody while no person is named.
   */
  readonly commentsBy?: string;
  /** The bytes of the deck this one was made in the look of, whose cards, tables and charts new ones are drawn as. */
  readonly deckLike?: () => Uint8Array | null;
}
/** A list a document's paragraphs use: its w:abstractNum's id, and the style most of its items have (null: none). */
export interface OwnList {
  readonly abstract: string;
  readonly style: string | null;
}
/** A session with none makes no file. */
export interface FileCreateDoor {
  create(input: {
    readonly name: string;
    readonly bytes: Uint8Array;
    readonly actor: ToolActor;
    readonly provenance: WriteProvenance;
  }): Promise<{ readonly file: FileId; readonly version: VersionId }>;
}
export interface DraftAdvance {
  readonly result: WriteResult;
  readonly draft: DraftRev;
}
/** The runtime hands these to the agent's registry as they are; the compiler checks the match there. */
export interface DocTurnFinding {
  readonly checker: string;
  readonly severity: "hard";
  readonly subject: string;
  readonly statement: string;
  readonly fix: CorrectedCall | null;
  readonly data: unknown;
}
export interface DocTurnCheck {
  readonly findings: readonly DocTurnFinding[];
  readonly checked: readonly string[];
  readonly notChecked: readonly string[];
  readonly end: readonly string[];
}
/** A workbook's write tools. */
export type SheetWriteTool =
  | "sheet.set"
  | "sheet.fill"
  | "sheet.insert"
  | "sheet.delete"
  | "sheet.format"
  | "sheet.tabs"
  | "sheet.chart";
/** The deck's; deck text goes through doc.edit, doc.insert, doc.delete and doc.format. */
export type DeckWriteTool =
  | "deck.bullets"
  | "deck.place"
  | "deck.slides"
  | "deck.table"
  | "deck.shapes"
  | "deck.picture"
  | "deck.style"
  | "deck.chart";
export type CloseReason =
  | "claim_accepted"
  | "closed_with_mismatch"
  | "end_of_turn"
  | "cancelled"
  | "died"
  | "budget_exhausted";
/**
 * Word's session, session/session.ts: the turn kernel (session/kernel/) over Word's FormatCore, with Word's reads.
 * Each tool method takes its input as the client sent it: the session repairs a near miss that has one right repair
 * and parses the rest, so a refusal of bad input is in the turn's ledger. `write` and `apply` are the two doors to
 * the one write path, the kernel's applyBatch and revertBatch: nothing else changes a draft.
 */
export interface DocSession {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly actor: ToolActor;
  /** The session's documents, each by its id and its file name. */
  documents(): Promise<readonly { readonly file: FileId; readonly name: string }[]>;
  outline(input: unknown, call: CallId): Promise<OutlineOutput | Refused>;
  /** The parts of a document that the policy keeps from changes, as its outline lists them. */
  protectedParts(file: FileId): readonly ProtectedPart[];
  read(input: unknown, call: CallId): Promise<ReadOutput | Refused>;
  /** Every story of the draft whole, its tables with their grids, as a folder lays them out: reads with no window. */
  stories(doc: FileId): Promise<readonly Projection[]>;
  apply(doc: FileId, batch: OpBatch, call: CallId): Promise<DraftAdvance>;
  check(input: unknown, call: CallId): Promise<CheckReport | Refused>;
  /**
   * The folder's one door: applyBatch's checks in order, from the base rule to the effect guard, on a copy of the
   * draft, each batch on the copy as the ones before it left it. It stores nothing: no call, key, ledger entry,
   * journal entry or draft; a person's newer version rebases the copy alone. Each result is what apply would answer,
   * with no refusal opened. The draft must be open already, as a read opens it; `trial` before one throws. `call` is
   * the call each result names.
   */
  trial(
    doc: FileId,
    batches: readonly OpBatch[],
    call: CallId,
  ): Promise<readonly (Applied | Refused)[]>;
  /** doc.render: the draft's pages drawn, with images only when the surface carries them. */
  render(input: unknown, call: CallId, o: RenderAsk): Promise<RenderDrawn | Refused>;
  /** Parses the claim with parseClaim first. */
  finish(input: unknown, call: CallId): Promise<FinishResult>;
  /** The client reported an UNKNOWN for this call. */
  clientUnknown(call: CallId, cause: Unknown["cause"]): Promise<void>;
  /** What the engine's turn checker returns for this turn. */
  turnCheck(): Promise<DocTurnCheck>;
  /** Commits a draft that passes the checks. Idempotent. */
  closeTurn(why: CloseReason): Promise<TurnStatement>;
  /**
   * The current draft number of each document the turn opened, with the draft and the base it opened on saved as
   * packages on demand, so a host may record each draft. `opened`: the base's draft number, as numbers
   * go on across a session's turns.
   */
  drafts(): readonly {
    readonly file: FileId;
    readonly draft: DraftRev;
    readonly opened: DraftRev;
    save(): Uint8Array;
    saveBase(): Uint8Array;
  }[];
  /** Each opened document's draft as it stands, with the names of its blocks, in the order of `drafts`. */
  states(): readonly DocState[];
}
export interface DocSessionDeps {
  readonly door: FileVersionDoor;
  readonly sidecar: DocSidecarStore;
  readonly entropy: Entropy;
  readonly clock: Clock;
  readonly policy: DocPolicy;
  readonly limits: OpenLimits;
  /**
   * Runs a search's regex first in a short-lived worker ended at its deadline: @agentic-office/tools/regex's
   * regexRunner. Required: a model's catastrophic pattern on the host's own thread would stall every call.
   */
  readonly regex: RegexRunner;
  /** Where doc.create puts a new file. Absent: doc.create is refused with format_not_served, serving none. */
  readonly create?: FileCreateDoor;
  /** Recalculates a workbook after every write. A host that serves no workbook gives NO_CALCULATOR. */
  readonly calculator: Calculator;
  /** What draws a deck's text, for fit after every write. A host that serves no deck gives NO_FONTS. */
  readonly fonts: FontMetricsSource;
  /** Slide images on request. A host that draws no slides gives NO_RENDERER. */
  readonly renderer: SlideRenderer;
  /** The session's other files, which deck.picture's `image` names. None: NO_ATTACHMENTS. */
  readonly attachments: SessionAttachments;
  /** PDFium, which reads a PDF's text and form layer and draws its pages. None: NO_PDFIUM. */
  readonly pdfium: PdfEngine;
  /** PDF.js, the second reader of every PDF write. None: NO_PDFJS. */
  /** null: a host that asks no second reader, as a call in one thread, whose files PDFium alone reads back. */
  readonly pdfjs: SecondReader | null;
  /** An office file to a PDF, which pdfium draws. Absent: no doc.render is served. */
  readonly converter?: OfficeConverter;
}

type DocumentEntry = Pick<TurnStatement["documents"][number], "changes" | "card">;
/** A draft's turn-statement entry by format: a workbook's goes in `workbooks`, a deck's in `decks`, a PDF's in `pdfs`. */
export interface FormatStatements {
  readonly docx: DocumentEntry;
  readonly xlsx: Pick<SheetDocumentStatement, "changes" | "card">;
  readonly pptx: Pick<DeckDocumentStatement, "changes" | "card">;
  readonly pdf: Pick<PdfDocumentStatement, "changes" | "card">;
}

/** wb-xa's switches, which DocPolicy.sheetView and sheetArm give when no arm is set. */
export const CONTROL_SHEET_VIEW: SheetViewSwitches = sheetSwitchesOf(CONTROL_SHEET_TABLE).view;
export const CONTROL_SHEET_ARM: SheetArmSwitches = sheetSwitchesOf(CONTROL_SHEET_TABLE).arm;
/** pa's switches, which DocPolicy.deckView and deckArm give when no arm is set. */
export const CONTROL_DECK_VIEW: DeckViewSwitches = deckSwitchesOf(CONTROL_DECK_TABLE).view;
export const CONTROL_DECK_ARM: DeckArmSwitches = deckSwitchesOf(CONTROL_DECK_TABLE).arm;
