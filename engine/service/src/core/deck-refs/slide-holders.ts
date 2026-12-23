// The holder registry (holders.ts) edits the tokens of the one slide part a change is on, so each of these is registered
// there, where holdersFor finds it before a slide goes, and answers a slide's delete here with token edits on the
// parts that name the slide, as run_rels answers outside it.
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import { partXml } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import type { SlideModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import {
  NOTHING,
  type DeckHolderKind,
  type DeckReferenceHolder,
  type TokenEdit,
} from "./holders.ts";

/** The slide a batch deletes, as every slide-level holder reads it. */
export interface SlideDeleted {
  readonly state: DeckState;
  readonly bound: BoundDeck;
  readonly slide: SlideModel;
  readonly anchor: AnchorId;
  /** Its number before any slide was added, moved or deleted, from 1. */
  readonly number: number;
  /** The same for the slide with this number in the draft. */
  readonly before: (number: number) => number;
  /** "remove": the person asked that links to the slide go with it. */
  readonly links: "refuse" | "remove";
}

/** A token edit on one part, on that part's tokens in the draft. */
export interface PartTokenEdit {
  readonly part: PartName;
  readonly edit: TokenEdit;
}

export type SlideHolderResult =
  | {
      readonly ok: true;
      readonly edits: readonly PartTokenEdit[];
      /** Relationships no markup names once the edits are made. */
      readonly unrelate: readonly { readonly source: PartName; readonly id: string }[];
      /** The receipt's removedWith lines. */
      readonly removed: readonly string[];
      /** Units whose line the edits change: a paragraph whose link to the slide goes. */
      readonly changed: readonly AnchorId[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

export interface SlideHolder {
  readonly kind: Extract<DeckHolderKind, "slide_links" | "sections" | "custom_shows">;
  deleted(d: SlideDeleted): SlideHolderResult;
}

export const NO_EDITS: SlideHolderResult = {
  ok: true,
  edits: [],
  unrelate: [],
  removed: [],
  changed: [],
};

/** The registry's entry for a slide-level holder: found by holdersFor, its work done by `deleted`. */
export const registered = (h: SlideHolder): DeckReferenceHolder => ({
  kind: h.kind,
  answers: ["slide_deleted"],
  rewrite: () => NOTHING,
});

/** An XML part's tokens in the draft, or null when the package has no such XML part. */
export function partTokens(doc: OpenDocument, part: PartName): XmlTokens | null {
  const r = partXml(doc, part);
  return r === undefined || !r.ok ? null : r.xml.tokens;
}
