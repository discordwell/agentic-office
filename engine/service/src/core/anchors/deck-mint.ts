// A deck's anchors: the first version draws one for every unit that needs one, in document order
// (core/pieces/nodes.ts); a slide an operation adds or duplicates mints every unit of the new slide in the same order
// from the proposal, the operation and the unit's index, so a replay mints the same anchors.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  Entropy,
  OpId,
  ProposalId,
} from "@agentic-office/types";
import type { DeckModel, SlideModel } from "../pml/index.ts";
import { deckNodes, slideNodes, type DeckNode } from "../pieces/nodes.ts";
import { drawAnchor, mintForOp } from "./mint.ts";

const entryOf = (n: DeckNode, anchor: AnchorId): DeckAnchorEntry => ({
  format: "pptx",
  anchor,
  kind: n.kind,
  slide: n.slide,
  path: n.path,
});

export function mintInitialDeckAnchors(
  deck: DeckModel,
  entropy: Entropy,
): AnchorMap<DeckAnchorEntry> {
  const issued = new Set<AnchorId>();
  const entries: DeckAnchorEntry[] = [];
  for (const n of deckNodes(deck)) {
    if (!n.required) continue;
    const anchor = drawAnchor(entropy, issued);
    issued.add(anchor);
    entries.push(entryOf(n, anchor));
  }
  return { entries, retired: [] };
}

/** The entries of a slide that operation `op` made, its units numbered from `from` in document order. */
export function mintSlideForOp(
  deck: DeckModel,
  slide: SlideModel,
  proposal: ProposalId,
  op: OpId,
  issued: ReadonlySet<AnchorId>,
  from = 0,
): DeckAnchorEntry[] {
  const seen = new Set(issued);
  return slideNodes(deck, slide)
    .filter((n) => n.required)
    .map((n, i) => {
      const anchor = mintForOp(proposal, op, from + i, seen);
      seen.add(anchor);
      return entryOf(n, anchor);
    });
}
