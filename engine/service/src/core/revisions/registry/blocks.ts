// The block each revision sits in: the nearest element above it that a view block shows (a paragraph, an object on a
// line of its own as a text box, a table, a row, a block control), else the block before it in its part, as the projection carries a deleted paragraph's changes to
// the block before. The body's last section properties belong to no block.
import type { AnchorId, PartName } from "@agentic-office/types";
import type { BoundDoc } from "../../anchors/bind.ts";
import type { ViewSource } from "../../projection/model.ts";

export interface BlockIndex {
  anchorAt(part: PartName, token: number): AnchorId | null;
}

function sourceToken(s: ViewSource): number {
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

function indexOf(bound: BoundDoc): BlockIndex {
  const byPart = new Map<
    PartName,
    { readonly at: Map<number, AnchorId>; readonly order: number[] }
  >();
  const parents = new Map<PartName, ArrayLike<number>>();
  const names = new Map<PartName, readonly string[]>();
  bound.stories.forEach((s, k) => {
    const part = s.story.part;
    const n = bound.view.wdoc.stories[k]?.named;
    if (n !== undefined) {
      parents.set(part, n.t.parent);
      names.set(part, n.name);
    }
    const entry = byPart.get(part) ?? { at: new Map<number, AnchorId>(), order: [] };
    byPart.set(part, entry);
    s.story.blocks.forEach((b, i) => {
      const token = sourceToken(b.source);
      const anchor = s.anchors[i];
      if (anchor !== undefined && b.source.k === "object") entry.at.set(b.source.piece.el, anchor);
      if (anchor !== undefined && !entry.at.has(token)) {
        entry.at.set(token, anchor);
        entry.order.push(token);
      }
    });
  });
  for (const e of byPart.values()) e.order.sort((a, b) => a - b);
  return {
    anchorAt(part, token) {
      const e = byPart.get(part);
      const parent = parents.get(part) ?? [];
      const name = names.get(part) ?? [];
      if (e === undefined || token < 0) return null;
      for (let a = token; a !== -1; a = parent[a] ?? -1) {
        const hit = e.at.get(a);
        if (hit !== undefined) return hit;
        if (name[a] === "w:sectPr" && name[parent[a] ?? -1] === "w:body") return null;
      }
      const before = e.order.filter((t) => t < token).at(-1) ?? e.order[0];
      return before === undefined ? null : (e.at.get(before) ?? null);
    },
  };
}
