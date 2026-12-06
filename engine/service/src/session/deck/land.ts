// A deck write or revert as the kernel lands it: the reopened draft, the history entry that the older-base rule and
// pa-text read (the units each op changed, by op, and the slide order), and the receipt in the person's words once
// the kernel has moved the draft.
import type {
  DeckApplied,
  DraftHistory,
  FormatApply,
  Landing,
} from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import type { DeckState } from "../../core/pieces/index.ts";
import { revertFacts, type RevertInput } from "./revert-facts.ts";
import type { BatchFacts, DeckDraft } from "./types.ts";

type History = Omit<DraftHistory<string>, "draft">;

/** The slide anchors of a draft in presentation order. */
export function slideOrderOf(s: DeckState): AnchorId[] {
  const b = bindDeckAnchors(s.deck, s.anchors);
  return s.deck.slides.flatMap((x) => {
    const a = b.anchorOf(x.key, "slide", []);
    return a === null ? [] : [a];
  });
}

function receiptOf(
  facts: BatchFacts,
  envelope: Parameters<Landing<DeckDraft, string, "pptx">["receipt"]>[0],
): DeckApplied {
  const { deckWide: _w, formats: _f, notes: _n, classes: _c, ...shown } = facts;
  return { ...envelope, ...shown, format: "pptx", mode: "direct" };
}

export function landDeckWrite(
  after: DeckDraft,
  applied: FormatApply<DeckDraft, "pptx"> & { readonly ok: true },
): Landing<DeckDraft, string, "pptx"> {
  const e = applied.effect;
  const changed: History["changed"] = [
    ...e.declared.map((d) => ({
      target: d.anchor as string,
      by: { kind: "your_op" as const, op: d.op },
    })),
    ...e.removed.map((r) => ({
      target: r.anchor as string,
      by: { kind: "your_op" as const, op: r.op },
    })),
  ];
  const facts = applied.next.facts;
  return {
    state: after,
    history: {
      changed: [...new Map(changed.map((c) => [c.target, c])).values()],
      coordinates: null,
      slideOrder: e.slideOrder,
    },
    notes: applied.notes,
    receipt: (envelope) => {
      if (facts === null) throw new Error("a deck write landed with no facts for its receipt");
      return receiptOf(facts, envelope);
    },
  };
}

/** A revert as op `op`: what came back, as revertFacts reads it, with those units as its history. */
export function landDeckRevert(r: RevertInput): Landing<DeckDraft, string, "pptx"> {
  const { facts, changed } = revertFacts(r);
  return {
    state: r.after,
    history: {
      changed: changed.map((target) => ({ target, by: { kind: "your_op" as const, op: r.op } })),
      coordinates: null,
      slideOrder: slideOrderOf(r.after),
    },
    notes: [],
    receipt: (envelope) => receiptOf(facts, envelope),
  };
}
