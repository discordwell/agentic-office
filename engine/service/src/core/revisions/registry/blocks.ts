// The block each revision sits in: the nearest element above it that a view block shows (a paragraph, an object on a
// line of its own as a text box, a table, a row, a block control), else the block before it in its part, as the projection carries a deleted paragraph's changes to
// the block before. The body's last section properties belong to no block.
import type { AnchorId, PartName } from "@agentic-office/types";
import type { BoundDoc, BoundStory } from "../../anchors/bind.ts";
import { joined, keptByRun } from "../../kept.ts";
import type { ViewSource } from "../../projection/model.ts";
import { countBelow } from "../../wml/names.ts";

export interface BlockIndex {
  anchorAt(part: PartName, token: number): AnchorId | null;
}

/** The token of the element a view block is of. */
export function sourceToken(s: ViewSource): number {
  switch (s.k) {
    case "p":
    case "object":
    case "sect":
      return s.para.at;
    case "tbl":
      return s.table.at;
    case "row":
      return s.cell?.at ?? s.row.at;
    case "sdt":
      return s.sdt.at;
  }
}

const INDEXES = new WeakMap<BoundDoc, BlockIndex>();

/** The index of a draft's blocks, made when it is first asked for a token. */
export const blockIndex = (bound: BoundDoc): BlockIndex => ({
  anchorAt(part, token) {
    const index = INDEXES.get(bound) ?? indexOf(bound);
    INDEXES.set(bound, index);
    return index.anchorAt(part, token);
  },
});

/** The anchors of a run of blocks, each by the tokens of its element; of two of one element, the first's. */
const anchorsByRun = keptByRun<ReadonlyMap<number, AnchorId>>();

function anchorsFrom({ story, anchors }: BoundStory, from: number, to: number): ReadonlyMap<number, AnchorId> {
  const at = new Map<number, AnchorId>();
  story.blocks.slice(from, to).forEach(({ source }, i) => {
    const anchor = anchors[from + i];
    if (anchor === undefined) return;
    if (source.k === "object") at.set(source.piece.el, anchor);
    const token = sourceToken(source);
    if (!at.has(token)) at.set(token, anchor);
  });
  return at;
}

const tokensOf = (stories: readonly BoundStory[]): number[] =>
  [...new Set(stories.flatMap((s) => s.story.blocks.flatMap((b, i) => (s.anchors[i] === undefined ? [] : [sourceToken(b.source)]))))].sort((a, b) => a - b);

function indexOf(bound: BoundDoc): BlockIndex {
  const byPart = new Map<PartName, ReadonlyMap<number, AnchorId>>();
  const parents = new Map<PartName, ArrayLike<number>>();
  const names = new Map<PartName, readonly string[]>();
  const orders = new Map<PartName, readonly number[]>();
  /** The tokens of the elements of a part's blocks, in order. */
  const orderOf = (part: PartName): readonly number[] => {
    const order = orders.get(part) ?? tokensOf(bound.stories.filter((s) => s.story.part === part));
    orders.set(part, order);
    return order;
  };
  bound.stories.forEach((s, k) => {
    const part = s.story.part;
    const n = bound.view.wdoc.stories[k]?.named;
    if (n !== undefined) {
      parents.set(part, n.t.parent);
      names.set(part, n.name);
    }
    if (!byPart.has(part)) byPart.set(part, joined([...anchorsByRun(s.story.blocks, [s.anchors], [], (from, to) => anchorsFrom(s, from, to))]));
  });
  return {
    anchorAt(part, token) {
      const at = byPart.get(part);
      const parent = parents.get(part) ?? [];
      const name = names.get(part) ?? [];
      if (at === undefined || token < 0) return null;
      for (let a = token; a !== -1; a = parent[a] ?? -1) {
        const hit = at.get(a);
        if (hit !== undefined) return hit;
        if (name[a] === "w:sectPr" && name[parent[a] ?? -1] === "w:body") return null;
      }
      const order = orderOf(part);
      const before = order[countBelow(order, token) - 1] ?? order[0];
      return before === undefined ? null : (at.get(before) ?? null);
    },
  };
}
