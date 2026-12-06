// What the deck's FormatCore holds per draft and per call. A draft is core/pieces' DeckState, with what the write that
// made it did, for its receipt, and the part names the proposal's ops took, so a replay takes them again. A call is its
// batch at draft `batch.base`, with the wire input a corrected call starts from.
import type {
  DeckApplied,
  DeckBatch,
  DeckWriteTool,
  DraftView,
} from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import type { DeckTurn } from "../../core/card/deck-card.ts";
import type { DeckState } from "../../core/pieces/index.ts";

/** The receipt's facts of one batch, read off the written draft. */
export type BatchFacts = Pick<
  DeckApplied,
  | "asked"
  | "words"
  | "pieces"
  | "slides"
  | "made"
  | "fit"
  | "departures"
  | "removedWith"
  | "reach"
  | "surfaces"
  | "boxes"
  | "order"
  | "said"
  | "members"
> & {
  /** The card's deck-wide lines: class and theme writes with their reach. */
  readonly deckWide: readonly string[];
  /** Each class write with the members that took its look. */
  readonly classes: DeckTurn["classes"];
  /** Span formats, for the card. */
  readonly formats: readonly {
    readonly anchor: string;
    readonly text: string;
    readonly set: string;
  }[];
  readonly notes: DeckApplied["notes"];
};

export interface DeckDraft extends DeckState {
  /** What the write that made this draft did; null for an opened version, a replay or a rebase. */
  readonly facts: BatchFacts | null;
  /** Part names the proposal's ops used. */
  readonly used: ReadonlySet<string>;
  /** What the turn's receipts said that the card lists: slide rows, deck-wide writes, what went with a change. */
  readonly turn: DeckTurn;
}

export const NO_DECK_TURN: DeckTurn = {
  rows: new Map(),
  deckWide: [],
  removedWith: [],
  classes: [],
};

/** The turn so far with one more write's facts. */
export function turnWith(t: DeckTurn, f: BatchFacts): DeckTurn {
  const rows = new Map(t.rows);
  for (const s of f.slides) rows.set(s.anchor, s.change === "relayout" ? "relayout" : s.change);
  return {
    rows,
    deckWide: [...t.deckWide, ...f.deckWide],
    classes: [...t.classes, ...f.classes],
    removedWith: [...t.removedWith, ...f.removedWith],
  };
}

/** The tools a deck call is sent as: the five deck writes, the four shared text writes, and doc.revert. */
export type DeckTool =
  | DeckWriteTool
  | "doc.edit"
  | "doc.insert"
  | "doc.delete"
  | "doc.format"
  | "doc.revert";

export interface DeckCall {
  readonly tool: DeckTool;
  readonly batch: DeckBatch;
  /** doc.revert's ops; null for every other call. */
  readonly revert: readonly OpId[] | null;
  /** The wire input after repairs, which a corrected call starts from. */
  readonly input: Readonly<Record<string, unknown>>;
}

export interface DeckParts {
  readonly state: DeckDraft;
  readonly batch: DeckCall;
  readonly target: string;
  readonly format: "pptx";
}
export type DeckView = DraftView<DeckDraft, string, "pptx">;
