// A restack: the targets moved to the front or back of their parent, one place forward or back, or to the front in the
// order the op lists them, within the slide's shape tree or their group; a piece's place in p:spTree is its z-order,
// back to front. Each parent's new order is kept across the batch's ops, and the anchors follow at the end: a piece
// keeps its anchor wherever it lands.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PlaceOp } from "@agentic-office/types";
import { pieceAt, type SlideModel } from "../../pml/index.ts";
import type { DeckAnchorEdits } from "../../anchors/deck-inherit.ts";
import type { Item } from "./place.ts";
import { parentToken, slotsOf } from "./slots.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork, Restack } from "./work.ts";

type Order = NonNullable<PlaceOp["order"]>;

/** The new order of a parent's pieces. `targets` holds them as the op lists them, the order "listed" puts them in. */
function reordered(order: readonly number[], targets: ReadonlySet<number>, how: Order): number[] {
  const out = [...order];
  if (how === "listed") return [...out.filter((k) => !targets.has(k)), ...targets];
  if (how === "front")
    return [...out.filter((k) => !targets.has(k)), ...out.filter((k) => targets.has(k))];
  if (how === "back")
    return [...out.filter((k) => targets.has(k)), ...out.filter((k) => !targets.has(k))];
  const swap = (a: number, b: number): void => {
    const x = out[a];
    const y = out[b];
    if (x === undefined || y === undefined) return;
    out[a] = y;
    out[b] = x;
  };
  if (how === "forward") {
    for (let k = out.length - 2; k >= 0; k--)
      if (targets.has(out[k] ?? -1) && !targets.has(out[k + 1] ?? -1)) swap(k, k + 1);
  } else
    for (let k = 1; k < out.length; k++)
      if (targets.has(out[k] ?? -1) && !targets.has(out[k - 1] ?? -1)) swap(k, k - 1);
  return out;
}

function childCount(slide: SlideModel, parent: readonly number[]): number {
  return parent.length === 0
    ? slide.pieces.length
    : (pieceAt(slide.pieces, parent)?.children.length ?? 0);
}

/** Restacks the targets by parent; true when any parent's order changed. */
export function restack(
  w: LookWork,
  how: Order,
  items: readonly Item[],
  id: OpId,
): boolean | RefusalReason {
  const byParent = new Map<string, Item[]>();
  for (const i of items) {
    const key = i.u.path.slice(0, -1).join(".");
    byParent.set(key, [...(byParent.get(key) ?? []), i]);
  }
  let changed = false;
  for (const list of byParent.values()) {
    const first = list[0];
    if (first === undefined) continue;
    const parent = first.u.path.slice(0, -1);
    const count = childCount(first.u.slide, parent);
    const t = w.d.plan.tokens(first.u.slide.part);
    const pt = parentToken(t, first.u.slide, parent);
    if (pt === null || slotsOf(t, pt)?.length !== count)
      return {
        code: "read_only_piece",
        anchor: first.u.anchor,
        why: "alternate_content",
        capability: null,
      };
    const r = w.restack(first.u.slide, parent, count);
    r.op = id;
    const targets = new Set(list.map((i) => i.u.path.at(-1) ?? -1));
    const next = reordered(r.order, targets, how);
    if (next.some((k, j) => k !== r.order[j])) changed = true;
    r.order = next;
  }
  return changed;
}

/** The anchor edits of every restack: each piece of a changed parent placed after the one now below it. */
export function restackEdits(w: LookWork): DeckAnchorEdits["moved"][number][] {
  const out: DeckAnchorEdits["moved"][number][] = [];
  for (const r of w.restacks.values()) {
    if (r.order.every((k, j) => k === j)) continue;
    const at = (k: number): AnchorId | null => anchorAt(w, r.slide, [...r.parent, k]);
    let before: AnchorId | null = null;
    for (const k of r.order) {
      const a = at(k);
      if (a === null) continue;
      const first = at(0);
      if (before === null && first !== null && a !== first)
        out.push({ op: r.op, anchor: a, to: { before: first } });
      else if (before !== null) out.push({ op: r.op, anchor: a, to: { after: before } });
      before = a;
    }
  }
  return out;
}

export const isIdentity = (r: Restack): boolean => r.order.every((k, j) => k === j);
