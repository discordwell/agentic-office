// What Word's reads return. The folder renders them.
import type { SourceAnchor } from "@agentic-office/tools";
import type { AnchorId, ChangeMode, FileId, StoryScope } from "@agentic-office/types";
import type { ConstructId } from "../coverage.ts";
import type { TurnLedger } from "../ledger.ts";
import type { StoryPlace } from "../placement.ts";
import type { Editability, Place, Projection, ProjectionHeader, TextBlock } from "../projection.ts";
import type { ProtectedPart, SlotCandidate } from "../refusal.ts";
import type { OutlineInput, SearchQuery } from "./inputs.ts";

export type OutlineOutput = { readonly documents: readonly DocSummary[] } | DocOutline;
export interface DocSummary {
  readonly doc: string;
  readonly file: FileId;
  readonly blocks: number;
  readonly mode: ChangeMode;
  readonly draftOpen: boolean;
}
export interface DocOutline {
  readonly header: ProjectionHeader;
  readonly blocks: number;
  readonly headings: readonly {
    readonly anchor: AnchorId;
    readonly level: number;
    readonly label: string | null;
    readonly text: string;
    /** The text as its line prints it, with its marks: set when lineMarks is on. */
    readonly marked?: string;
    readonly blocks: number;
    readonly pendingByOthers: number;
  }[];
  readonly counts: { readonly [K in ConstructId]?: number };
  /** Of counts["comment.thread"], which counts each w:comment, the ones that reply to another. */
  readonly replies: number;
  readonly stories: readonly {
    readonly scope: StoryScope;
    readonly blocks: number;
    readonly editable: Editability;
    /** A header's or footer's sections and pages. */
    readonly shows?: readonly StoryPlace[];
    /** What protects a story that is protected_part. */
    readonly part?: ProtectedPart;
  }[];
  readonly pendingRevisions: { readonly yours: number; readonly others: number };
  /** The slots a template offers: content controls by tag, merge fields and {{name}} tags. */
  readonly slots: readonly SlotCandidate[];
  readonly protectedParts: readonly ProtectedPart[];
  readonly turn: TurnLedger;
  /** Headings deeper than depth, or past the result budget. */
  readonly notListed: number;
  readonly footer:
    | { readonly complete: true }
    | { readonly complete: false; readonly next: OutlineInput };
  readonly sources: readonly SourceAnchor[];
}
export interface ReadOutput {
  readonly projection: Projection;
  readonly sources: readonly SourceAnchor[];
}
export interface SearchOutput {
  readonly header: ProjectionHeader;
  /** The query as the search ran it. The first line names it. */
  readonly query: SearchQuery;
  /** The heading whose section was searched, or null: every text part. */
  readonly within: AnchorId | null;
  /** A literal. Search never reads a window. */
  readonly searched: "whole_document";
  /** Opaque units whose text the search cannot read. Printed before END. */
  readonly notSearched: readonly {
    readonly construct: "textbox" | "drawing.floating" | "control.block";
    readonly count: number;
  }[];
  /** The exact count, even when hits are cut at limit. */
  readonly total: number;
  readonly hits: readonly SearchHit[];
  /** The full text of every matched block, so expect needs no read. */
  readonly blocks: readonly TextBlock[];
  /** false when total exceeds limit. */
  readonly complete: boolean;
  readonly sources: readonly SourceAnchor[];
}
export interface SearchHit {
  readonly anchor: AnchorId;
  readonly scope: StoryScope;
  readonly place: Place;
  /** The nth match in this block, of how many. */
  readonly occurrence: number;
  readonly of: number;
  readonly before: string;
  readonly match: string;
  readonly after: string;
  /** before, match and after as the line prints them, with their marks: set when lineMarks is on. */
  readonly marked?: { readonly before: string; readonly match: string; readonly after: string };
  /** true when the match needed look-alike folding. */
  readonly folded: boolean;
  readonly editable: Editability;
  /** In a header or footer: its sections and pages. */
  readonly shows?: readonly StoryPlace[];
  /** In a table: its row's first cell's text and its column's header cell's, "" for none. */
  readonly names?: { readonly row: string; readonly column: string };
  /** In a comment: its author, whether it replies, and the block its thread is listed under. */
  readonly comment?: {
    readonly author: string;
    readonly reply: boolean;
    readonly on: AnchorId | null;
  };
}
