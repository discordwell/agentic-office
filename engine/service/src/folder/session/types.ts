// What a folder session holds for one turn: per document, the rendering its folder is compared with and what this
// turn's saves did to it; for the turn, the failed-edit ledger, the stored results a repeat is answered from, and
// the facts of the last save, which its text is rendered from.
import type { DisplacedOp, DocSession, OpBatch, ProjectionHeader } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderNote,
  FolderStore,
  FolderSwitches,
  LineAt,
  SaveResult,
} from "@agentic-office/contracts/folder";
import type { AnchorId, CallId, FileId, OpId, ToolActor } from "@agentic-office/types";
import type { SaveFacts } from "../results/index.ts";
import type { FailedEdits } from "./ledger.ts";

/** An agent's edit a person's version replaced: the folder's form of v1's DisplacedOp, with no operation id. */
export interface DisplacedEdit {
  readonly anchor: AnchorId;
  /** The agent's line, "" for a line it had deleted. */
  readonly yours: string;
  /** The person's line, "" for a block the person deleted. */
  readonly theirs: string;
  readonly actor: ToolActor;
  readonly at: LineAt;
  /** A save already named it as `displaced`. */
  reported: boolean;
}

/** An operation of this turn's saves that a person's version displaced, by the folder line it was on. */
export interface DisplacedSave {
  readonly op: DisplacedOp;
  readonly line: AnchorId;
  readonly at: LineAt | null;
  /** The line has left the folder, and `at` is where it was. */
  readonly gone: boolean;
  /** A result has named it. */
  shown: boolean;
}

/** A block's text when this turn first changed it and now; null: it was not there, or it is deleted. */
export interface NetText {
  readonly first: string | null;
  last: string | null;
}

export interface DocFolder {
  readonly file: FileId;
  /** The document's file name, "Stormwater fee notice.docx". */
  readonly name: string;
  /** The folder's name in the working directory, which an edit notice's path starts with. */
  readonly folder: string;
  base: FolderBase;
  header: ProjectionHeader;
  /** How many of the head's changedSinceBase notes the agent was told of. */
  noted: number;
  readonly displaced: DisplacedEdit[];
  readonly displacedOps: DisplacedSave[];
  /** What this turn's saves did to each block, for a saved line put back. */
  readonly start: Map<AnchorId, string>;
  readonly ops: Map<AnchorId, OpId[]>;
  /** The line each block was shown on, by the anchor that line starts with, over every rendering this turn. */
  readonly heldBy: Map<AnchorId, AnchorId>;
  /** Each block this turn's receipts changed. */
  readonly net: Map<AnchorId, NetText>;
  /** The lines this turn's saves inserted, in order: the anchor each line now starts with, and moved lines. */
  readonly inserted: AnchorId[];
  readonly moved: Map<AnchorId, AnchorId>;
  /** Each table this turn's saves inserted, by the line of its first row: its head line is the core's. */
  readonly tables: Map<AnchorId, AnchorId>;
  /** The ↳ lines this turn's saves wrote or turned, as typed after "↳ ", by the line they are under: a comment, a
   * reply, a resolve or a review. */
  readonly threads: Map<AnchorId, string[]>;
  /** The blocks whose comments this turn's saves wrote or resolved: a cell's, whose line is its row's. */
  readonly commented: Set<AnchorId>;
  /** Each style this turn's styles.md lines spaced, by its name in lower case, to the paragraph its op named. */
  readonly styled: Map<string, AnchorId>;
  /** The tables a save of the session kept by its rule (diff/table-keep.ts), which no later save keeps again. */
  readonly kept: Set<AnchorId>;
  /** Those this turn's saves kept. */
  readonly keptNow: Set<AnchorId>;
}

/** One document's part of a save: what it read and what the diff and plan made of it. */
export interface DocSave {
  readonly doc: DocFolder;
  /** Each file as the agent left it. */
  readonly agent: ReadonlyMap<string, string>;
  readonly changes: readonly FolderChange[];
  readonly notes: readonly FolderNote[];
}

export interface Stored {
  readonly key: string;
  readonly result: SaveResult;
  readonly facts: readonly SaveFacts[];
  /** Each document's batches, sent again through apply while the turn is open (Idempotency). */
  readonly batches: readonly { readonly file: FileId; readonly batch: OpBatch }[];
}

export interface SessionState {
  readonly doc: DocSession;
  readonly store: FolderStore;
  readonly switches: FolderSwitches;
  readonly docs: DocFolder[];
  readonly ledger: FailedEdits;
  readonly stored: Stored[];
  /** The doc_save calls whose batches stand: only these changed the draft, so only their UNKNOWN goes to the core. */
  readonly applied: Set<CallId>;
  /** The last save's claim closed the turn: accepted, or a second one not accepted. A later save reopens it. */
  closed: boolean;
  /** A save applied this turn. */
  saved: boolean;
  /** The layout notes the last save that wrote showed: a save whose pages make one not among them is held open. */
  shown: readonly string[];
  /** The turn closed at a declined or asked claim after a fault, over folder changes it did not save. */
  unwritten: boolean;
  /** The facts of the last save, its text's source; and the last refusal, which the checker repeats. */
  last: readonly SaveFacts[];
  lastRefused: readonly SaveFacts[] | null;
  /** What a person changed since the last save, as lines the next save's result carries. */
  readonly since: string[];
  /** The lines the last save's result carries. */
  told: readonly string[];
  /** A call id for the session's own reads, which no client sent. */
  call(): CallId;
}
