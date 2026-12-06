import type { Brand } from "@agentic-office/ids";

export type {
  ToolActor,
  Brand,
  CallId,
  Clock,
  Entropy,
  SessionId,
  Sha256,
  TurnId,
} from "@agentic-office/ids";
export type { ContentHash, FileId, VersionId } from "@agentic-office/files";

/** "k3f9am": six characters, the last a check character (anchor.ts). */
export type AnchorId = Brand<string, "AnchorId">;
/** Counts applied batches in one proposal, from 0. A new turn opens a new proposal at 0. */
export type DraftRev = Brand<number, "DraftRev">;
/** Numbers the operations of one proposal, from 1. */
export type OpId = Brand<number, "OpId">;
/** "rev:412": the w:id of a revision in this package. */
export type RevisionKey = Brand<string, "RevisionKey">;
/** "cmt:3" */
export type CommentKey = Brand<string, "CommentKey">;
/** The draft of one turn on one document. */
export type ProposalId = Brand<string, "ProposalId">;
export type IdempotencyKey = Brand<string, "IdempotencyKey">;
/** "/word/document.xml" */
export type PartName = Brand<string, "PartName">;
/** Policy on the document. Never a tool argument. */
export type ChangeMode = "tracked" | "direct";
export type StoryScope = "body" | `hdr${number}` | `ftr${number}` | "fn" | "en" | "cmt";
/** w:date, to the second. Unique per document. */
export interface TurnStamp {
  readonly author: string;
  readonly date: string;
  /**
   * The dates of this session's earlier turns on the document, when the session counts their changes as its own: a
   * change by the same author with one of these dates is the turn's to rewrite (ownStamp). ao's commands set it.
   */
  readonly earlier?: readonly string[];
  /**
   * Every change by the author is the turn's own, whatever its date, as Word counts a change under the same user name
   * as yours (so a second save stacked its deletions on the first one's insertions).
   */
  readonly byAuthor?: true;
}
