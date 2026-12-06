// Binding a deck's anchor map to its model: every entry names a unit of its kind at its slide and path, and every
// unit that needs an anchor has one. A bullet group's entry names the group that holds the paragraph at its path. A
// map that does not fit its deck is a core fault, and binding says so.
import type {
  AnchorId,
  AnchorMap,
  DeckAnchorEntry,
  DeckNodeKind,
  SlideKey,
} from "@agentic-office/types";
import type { DeckModel } from "../pml/index.ts";
import { deckNodes, nodeKey, type DeckNode } from "../pieces/nodes.ts";
import { AnchorMapMismatch } from "./bind.ts";

export interface BoundDeck {
  readonly deck: DeckModel;
  readonly map: AnchorMap<DeckAnchorEntry>;
  /** Every unit in document order, whether or not it has an anchor. */
  readonly nodes: readonly DeckNode[];
  anchorOf(slide: SlideKey, kind: DeckNodeKind, path: readonly number[]): AnchorId | null;
  /** The unit an anchor names now: a bullet group with its current paragraphs. */
  nodeOf(anchor: AnchorId): DeckNode | null;
}

const where = (e: { slide: SlideKey; kind: DeckNodeKind; path: readonly number[] }): string =>
  `the ${e.kind} at [${e.path.join(", ")}] of slide ${e.slide}`;

/** The group node that holds paragraph `path` of its piece, or null. */
function groupOf(groups: ReadonlyMap<string, DeckNode[]>, e: DeckAnchorEntry): DeckNode | null {
  const piece = e.path.slice(0, -1);
  const p = e.path.at(-1) ?? -1;
  const list = groups.get(nodeKey(e.slide, "piece", piece)) ?? [];
  return list.find((g) => g.span !== undefined && g.span[0] <= p && p <= g.span[1]) ?? null;
}

const cache = new WeakMap<AnchorMap<DeckAnchorEntry>, WeakMap<DeckModel, BoundDeck>>();

export function bindDeckAnchors(deck: DeckModel, map: AnchorMap<DeckAnchorEntry>): BoundDeck {
  const hit = cache.get(map)?.get(deck);
  if (hit !== undefined) return hit;
  const nodes = deckNodes(deck);
  const byKey = new Map(nodes.map((n) => [nodeKey(n.slide, n.kind, n.path), n] as const));
  const groups = new Map<string, DeckNode[]>();
  for (const n of nodes)
    if (n.kind === "bullet_group") {
      const k = nodeKey(n.slide, "piece", n.path.slice(0, -1));
      groups.set(k, [...(groups.get(k) ?? []), n]);
    }
  const anchors = new Map<string, AnchorId>();
  const units = new Map<AnchorId, DeckNode>();
  for (const e of map.entries) {
    const n =
      e.kind === "bullet_group" ? groupOf(groups, e) : byKey.get(nodeKey(e.slide, e.kind, e.path));
    if (n === undefined || n === null)
      throw new AnchorMapMismatch(`{${e.anchor}} names ${where(e)}, which the deck does not hold`);
    const k = nodeKey(n.slide, n.kind, n.path);
    if (anchors.has(k)) throw new AnchorMapMismatch(`two anchors name ${where(n)}`);
    if (units.has(e.anchor)) throw new AnchorMapMismatch(`{${e.anchor}} names two units`);
    anchors.set(k, e.anchor);
    units.set(e.anchor, n);
  }
  for (const n of nodes)
    if (n.required && !anchors.has(nodeKey(n.slide, n.kind, n.path)))
      throw new AnchorMapMismatch(`no anchor for ${where(n)}`);
  const out: BoundDeck = {
    deck,
    map,
    nodes,
    anchorOf: (slide, kind, path) => anchors.get(nodeKey(slide, kind, path)) ?? null,
    nodeOf: (anchor) => units.get(anchor) ?? null,
  };
  const byDeck = cache.get(map) ?? new WeakMap<DeckModel, BoundDeck>();
  byDeck.set(deck, out);
  cache.set(map, byDeck);
  return out;
}
