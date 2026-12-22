// The overlaps among a batch's slide ops: batch_overlap when a slide is deleted and also moved, hidden or given a
// layout, when two ops move, hide or relayout one slide, or when two moves name one destination; last_slide when the
// batch would leave the deck with none. Copying a slide the batch deletes, or adding one after it, is no overlap: the
// slide phase adds and copies before it deletes. Edits of a deleted slide's words are the kernel's to refuse, as they
// are another phase's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, SlideOp } from "@agentic-office/types";
import type { DeckState } from "../../pieces/state.ts";

type Aspect = "delete" | "move" | "show" | "background" | "layout";

const ASPECT: Readonly<Partial<Record<SlideOp["op"], Aspect>>> = {
  delete_slide: "delete",
  move_slide: "move",
  hide_slide: "show",
  unhide_slide: "show",
  set_background: "background",
  apply_layout: "layout",
  add_placeholder: "layout",
};

export function overlap(
  draft: DeckState,
  ops: readonly SlideOp[],
): { readonly reason: RefusalReason; readonly index: number } | null {
  const writes = new Map<AnchorId, { aspect: Aspect; index: number }[]>();
  const destinations = new Map<string, number>();
  for (const [index, op] of ops.entries()) {
    const aspect = ASPECT[op.op];
    if (aspect === undefined || !("slide" in op)) continue;
    const had = writes.get(op.slide) ?? [];
    const clash = had.find(
      (w) => w.aspect === aspect || w.aspect === "delete" || aspect === "delete",
    );
    if (clash !== undefined)
      return {
        reason: { code: "batch_overlap", first: clash.index, second: index, anchor: op.slide },
        index,
      };
    writes.set(op.slide, [...had, { aspect, index }]);
    if (op.op !== "move_slide") continue;
    const first = destinations.get(op.after);
    if (first !== undefined)
      return { reason: { code: "batch_overlap", first, second: index, anchor: op.slide }, index };
    destinations.set(op.after, index);
  }
  const deletes = ops.flatMap((op, index) => (op.op === "delete_slide" ? [{ op, index }] : []));
  const adds = ops.filter((op) => op.op === "add_slide" || op.op === "duplicate_slide").length;
  const last = deletes.at(-1);
  if (last !== undefined && draft.deck.slides.length + adds - deletes.length <= 0)
    return { reason: { code: "last_slide", slide: last.op.slide }, index: last.index };
  return null;
}
