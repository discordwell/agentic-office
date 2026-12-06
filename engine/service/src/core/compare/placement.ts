// Where an inserted block goes in the earlier version: after the last block of the earlier version that comes before
// it in reading order, in the same container (the story's root, or the same cell of the paired row). At the start
// of the body it goes before the first block. Elsewhere a container's start has no block to follow, and the anchor
// map can place a new block only after one (core/anchors/inherit.ts), so that insertion is not written.
import type { UnwritableKind } from "@agentic-office/contracts";
import type { Item } from "./sides.ts";
import type { StoryCompare } from "./steps.ts";

export type Placement =
  | { readonly k: "after"; readonly at: Item }
  | { readonly k: "before"; readonly at: Item }
  | { readonly k: "none"; readonly why: UnwritableKind; readonly detail: string };

/** b's item index to a's, for the pairs of one story. */
export function partners(c: StoryCompare): Map<number, Item> {
  const out = new Map<number, Item>();
  for (const s of c.steps) if (s.k === "pair") out.set(s.b.index, s.a);
  return out;
}

/** The container in the earlier version that holds the place of b's block, or why there is none. */
function containerOf(
  c: StoryCompare,
  y: Item,
  pairsB: ReadonlyMap<number, Item>,
): string | Placement {
  if (y.row < 0) return y.parent;
  const row = pairsB.get(y.row);
  if (row === undefined)
    return { k: "none", why: "table_structure", detail: "its table row is new" };
  const cells = row.block.body.k === "row" ? row.block.body.cells.length : 0;
  if (y.column >= cells)
    return { k: "none", why: "table_structure", detail: "its table cell is new" };
  return `${row.block.path.join(".")}.${y.column}`;
}

/** The placement of the insertion at step k. */
export function placeAt(c: StoryCompare, k: number, pairsB: ReadonlyMap<number, Item>): Placement {
  const step = c.steps[k];
  if (step?.k !== "ins") return { k: "none", why: "object", detail: "not an insertion" };
  const container = containerOf(c, step.b, pairsB);
  if (typeof container !== "string") return container;
  for (let i = k - 1; i >= 0; i--) {
    const s = c.steps[i];
    const x = s === undefined || s.k === "ins" ? null : s.a;
    if (x !== null && x.parent === container) return { k: "after", at: x };
  }
  const first = c.a?.items.find((x) => x.parent === container);
  if (container === "" && c.scope === "body" && first !== undefined)
    return { k: "before", at: first };
  return {
    k: "none",
    why: "container_edge",
    detail: container === "" ? `the start of the ${c.scope} story` : "the start of a table cell",
  };
}
