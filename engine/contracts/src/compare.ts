// The compare engine's result: the change list between two versions of a document, read in each version's accepted
// view as Word's Compare reads it, and what a redline of them cannot write as tracked revisions. core/compare in
// @agentic-office/service makes these; the join and the scope check read them.
import type { AnchorId, BlockKind, PartName, StoryScope } from "@agentic-office/types";
import type { Place } from "./projection.ts";

/**
 * changed: the block's words changed in place. rewritten: its word diff keeps less than an eighth of the longer
 * side's text, so it reads as a deletion and an insertion. formatted: only its properties differ.
 */
export type ChangeKind = "changed" | "rewritten" | "inserted" | "deleted" | "formatted";

/** One side of a change: the block as that version shows it, every pending change accepted. */
export interface ChangeSide {
  /** null when that version carries no anchor map. */
  readonly anchor: AnchorId | null;
  readonly kind: BlockKind;
  readonly place: Place;
  /** Match text: ⟦…⟧ tokens for objects, ⇥ for a tab, ↵ for a line break. "" for a block that shows no text. */
  readonly text: string;
}

export interface DocChange {
  readonly kind: ChangeKind;
  readonly scope: StoryScope;
  /** null for an inserted block. */
  readonly before: ChangeSide | null;
  /** null for a deleted block. */
  readonly after: ChangeSide | null;
  /** The runs of words the change removes and adds, in order. A whole block for an insertion or a deletion. */
  readonly deleted: readonly string[];
  readonly inserted: readonly string[];
  readonly wordsDeleted: number;
  readonly wordsInserted: number;
}

/** A difference a redline cannot write as an insertion or a deletion of text. */
export type UnwritableKind =
  | "formatting"
  | "table_structure"
  | "section"
  | "style_definition"
  | "numbering_definition"
  | "comment"
  | "object"
  | "needs_part"
  | "needs_style"
  | "needs_relationship"
  | "container_edge";
export const UNWRITABLE_KINDS: readonly UnwritableKind[] = [
  "formatting",
  "table_structure",
  "section",
  "style_definition",
  "numbering_definition",
  "comment",
  "object",
  "needs_part",
  "needs_style",
  "needs_relationship",
  "container_edge",
];

export interface Unwritable {
  readonly kind: UnwritableKind;
  /** null for a difference of the package, such as a style definition. */
  readonly scope: StoryScope | null;
  readonly before: AnchorId | null;
  readonly after: AnchorId | null;
  /** The part that holds it, when it is not a block. */
  readonly part: PartName | null;
  readonly detail: string;
}

export interface ChangeTotals {
  readonly changed: number;
  readonly rewritten: number;
  readonly inserted: number;
  readonly deleted: number;
  readonly formatted: number;
  /** "+120 −35 words". */
  readonly wordsInserted: number;
  readonly wordsDeleted: number;
}

/** How much work the compare did, for the size check: the blocks it read and the token pairs its word diffs compared. */
export interface CompareMeasure {
  readonly blocksBefore: number;
  readonly blocksAfter: number;
  readonly tokenPairs: number;
}

export type SideName = "before" | "after";

export interface ChangeList {
  /** In reading order: each story in turn, a deletion before the insertion that takes its place. */
  readonly changes: readonly DocChange[];
  readonly totals: ChangeTotals;
  readonly unwritable: readonly Unwritable[];
  readonly measure: CompareMeasure;
}
