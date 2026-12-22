// What doc_save's result reports, before it is text: each change by file, line and anchor, what a save proved
// unchanged, the claim, and the lines it rewrote. results.ts renders it.
import type { ChangeCard } from "../change-card.ts";
import type { ClaimMismatch } from "../checks.ts";
import type { ReceiptNote } from "../receipt-notes.ts";
import type { AnchorId, ChangeMode, DocOp } from "@agentic-office/types";
import type { FolderNote, FolderProblem, LineAt } from "./types.ts";

/** "under "2. How to appeal"", or a cell's place in its table. */
export type Where =
  | { readonly under: string }
  | { readonly row: number; readonly column: number }
  | null;
/**
 * What a save did by its own rule to the keep with next of a table's rows: kept its last two together; took that off
 * again, as the row they were kept for is deleted; or held what the table's line says to the rows it has now.
 */
export interface KeptRows {
  readonly table: AnchorId;
  readonly how: "kept" | "freed" | "held";
}
export type ChangeLine =
  | {
      readonly k: "text";
      readonly at: LineAt;
      readonly anchor: AnchorId;
      readonly where: Where;
      /**
       * Each change in the line, its words before and now: two changes parted by unchanged words are two spans. `whole`:
       * a stretch a tracked save struck whole and typed whole, one deletion and one insertion in the file.
       */
      readonly spans: readonly {
        readonly was: string;
        readonly now: string;
        readonly whole?: true;
      }[];
      readonly landed: Landed | null;
      readonly kept: readonly string[];
      /** The objects the change deleted, as a receipt names them: "⟦picture⟧". */
      readonly objects: readonly string[];
      /** The look the words typed into an empty cell got: "made Arial, 9 pt, as the cells around it". */
      readonly made?: string;
    }
  | {
      readonly k: "deleted";
      readonly at: LineAt;
      readonly anchor: AnchorId;
      readonly text: string;
      readonly objects: readonly string[];
      /** The pending deletions that went with it, as "Rosa Field's pending deletion of "all "", or "your …". */
      readonly struck?: readonly string[];
      /** A header's or footer's line that went with the section break of the only section that showed it. */
      readonly unshown?: true;
      /** Its words went and its paragraph stays, empty: a cell, note or story keeps its last. */
      readonly emptied?: true;
      /** The emptied paragraph was a list's item: its bullet or number went with its words. */
      readonly unlisted?: true;
    }
  | {
      readonly k: "inserted";
      readonly at: LineAt;
      readonly anchors: readonly AnchorId[];
      /** "after the table", "after {x}", "before {x}". */
      readonly place: string;
      readonly text: string;
      readonly style: string | null;
      readonly like: AnchorId | null;
      /** It is the paragraph `like` itself, moved here (NewBlock.moved). */
      readonly moved?: true;
      /** What a list item or a numbered heading prints before its words: "item 3.", "numbered 2.1", "bullet". */
      readonly item?: string;
      /** The direct look it took, the one most lines of its style have, in words. */
      readonly look: readonly string[];
      /** Its own look words as the folder the save left shows them, in place of `look` where its line asked for one. */
      readonly own?: readonly string[];
      /** The language its line marks its every word with, a tag such as "es-ES". */
      readonly language?: string;
      /** What the insert landed as, on its last new line; null on the others. */
      readonly landed: Landed | null;
    }
  | {
      /** A row, a column or a format change, in words. */
      readonly k: "op";
      readonly at: LineAt;
      readonly anchor: AnchorId | null;
      readonly words: string;
      /** A decision's words, when it took or brought back some; null for any other op. */
      readonly landed: Landed | null;
      /** What the save did that no line asked, such as a table it widened with its section's text. */
      readonly unasked?: true;
      /** A note of the report's looks says it whole, as a style's new typeface: it is counted and not said again. */
      readonly noted?: true;
    };
/**
 * An existing comment a tracked save left on deleted words only, which Word does not show until the change is decided:
 * its line in the folder the save left, and that line's words up to the mark (after.ts in folder/results).
 */
export interface Unshown {
  readonly at: LineAt;
  readonly comment: string;
}
/** The words a change deleted and inserted, as its receipt counts them. */
export interface Landed {
  readonly deleted: number;
  readonly inserted: number;
}
export interface Unchanged {
  readonly everyOtherBlock: boolean;
  readonly headersFooters: boolean;
  readonly footnotes: number;
  readonly endnotes: number;
  /** Threads on blocks the save did not change, and every thread of the document. */
  readonly comments: { readonly kept: number; readonly of: number };
  readonly parts: number;
}
/** A line a mismatch names: what a claim of it may quote, its text now and the ↳ lines this turn wrote under it. */
export interface ClaimedLine {
  readonly anchor: string;
  /** The line's text now, a row's as its cells; null for a line with none, as a deleted one. */
  readonly text: string | null;
  /** Each ↳ line this turn wrote or turned under it, as typed after "↳ ". */
  readonly attached: readonly string[];
}
export type ClaimReport =
  | { readonly k: "accepted"; readonly version: string | null }
  | {
      readonly k: "mismatch";
      readonly attemptsLeft: 0 | 1;
      /** What the claim's changes name: anchors, and "+" for a new block. */
      readonly named: readonly string[];
      readonly mismatches: readonly ClaimMismatch[];
      readonly lines: readonly ClaimedLine[];
    }
  | {
      /** The last attempt did not match, so the turn closed and its changes were saved as they pass. */
      readonly k: "closed";
      /** The version the turn saved; null: nothing was, because the changes failed the checks or there were none. */
      readonly version: string | null;
      readonly failedChecks: boolean;
      readonly named: readonly string[];
      readonly mismatches: readonly ClaimMismatch[];
      readonly lines: readonly ClaimedLine[];
    };
export interface Rewritten {
  readonly file: string;
  readonly lines: readonly (
    | { readonly line: number; readonly reads: string }
    | { readonly line: number; readonly starts: AnchorId }
  )[];
}
/** A change not saved with the refused lines: by its lines (every line of an insert), a deletion by its anchors. */
export type Held =
  | { readonly lines: readonly LineAt[] }
  | { readonly deleted: readonly AnchorId[] };
/** A line a partial save did not write and kept on another line than the agent wrote it on: that line, and its words. */
export interface MovedLine {
  readonly at: LineAt;
  readonly wrote: string;
}
export type SaveReport =
  | {
      readonly outcome: "applied";
      readonly replayed: boolean;
      readonly changes: number;
      readonly draft: { readonly before: number; readonly after: number };
      /** How the changes stand in the file: "direct" too for a tracked save's that Word has no tracked form for. */
      readonly mode: ChangeMode;
      /** The save was to track its changes, and Word has a tracked form for none of them. */
      readonly untracked?: true;
      readonly author: string;
      /** The kind of each operation the save wrote, which the first line's "tracked as" or "written as" follows. */
      readonly kinds: readonly DocOp["op"][];
      readonly lines: readonly ChangeLine[];
      readonly marks: readonly Extract<FolderNote, { note: "marks_given" }>[];
      readonly notes: readonly FolderNote[];
      /** What the core noted of a new table's look, a style's spacing and removed spacer lines. */
      readonly looks?: readonly ReceiptNote[];
      /** The tables whose rows' keeps the save set by its own rule and not as a change. */
      readonly kept?: readonly KeptRows[];
      readonly unshown?: readonly Unshown[];
      readonly claim: ClaimReport;
      readonly rewritten: readonly Rewritten[];
      readonly unchanged: Unchanged | null;
      /** The turn's card for this document once the claim closed the turn; null while it is open. */
      readonly card: ChangeCard | null;
      /** Each deleted line's claim whose `now` said so in words, which the save read as "": the anchor as written. */
      readonly repaired: readonly { readonly anchor: string; readonly now: string }[];
      /** A built closing save's record (built.ts): its body as doc.finish prints it, and the head of an open turn. */
      readonly built?: { readonly body: readonly string[]; readonly open: string | null };
    }
  | {
      /** The valid changes applied and the refused lines left in the folder; no claim judged. */
      readonly outcome: "partial";
      readonly changes: number;
      readonly draft: { readonly before: number; readonly after: number };
      /** How the changes stand in the file: "direct" too for a tracked save's that Word has no tracked form for. */
      readonly mode: ChangeMode;
      /** The save was to track its changes, and Word has a tracked form for none of them. */
      readonly untracked?: true;
      readonly author: string;
      readonly kinds: readonly DocOp["op"][];
      readonly lines: readonly ChangeLine[];
      readonly notes: readonly FolderNote[];
      /** What the core noted of what it wrote, as the applied report's. */
      readonly looks?: readonly ReceiptNote[];
      readonly rewritten: readonly Rewritten[];
      readonly problems: readonly FolderProblem[];
      readonly held: readonly Held[];
      /** The refused lines the folder holds on their style's line, under another marker than the agent wrote. */
      readonly moved?: readonly MovedLine[];
      /** The note marks on the lines not written that read otherwise in the folder now: "[^3]" is "[^5]". */
      readonly marks?: readonly { readonly was: string; readonly reads: string }[];
      /** The tables whose rows' keeps the save set by its own rule and not as a change. */
      readonly kept?: readonly KeptRows[];
      readonly unshown?: readonly Unshown[];
      /** pages.md's notes this turn made, which held a save with no refused line open. */
      readonly pages?: readonly string[];
    }
  | {
      readonly outcome: "refused";
      readonly problems: readonly FolderProblem[];
      /** The changes that would save, by line; a deletion by its anchor. */
      readonly held: readonly Held[];
      readonly marks: readonly Extract<FolderNote, { note: "marks_given" }>[];
    };
