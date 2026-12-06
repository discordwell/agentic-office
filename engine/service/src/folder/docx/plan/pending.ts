// Operations on blocks a save makes: a new list's set_list names its new block before the core has minted an
// anchor for it, as "@change.block". The save fills each from the receipt of the insert that made the block: the
// trial's for the trial, the apply's for the apply, so no anchor is guessed.
import type { Applied, OpBatch } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";

const LOCAL = /^@(\d+)$/u;
const PENDING = /^@\d+\.\d+$/u;

export const isPending = (a: string | undefined): boolean => a !== undefined && PENDING.test(a);

/** An op with its anchor, and a set_list's `like`, given by `at`. */
function reanchored(op: DocOp, at: (a: AnchorId) => AnchorId): DocOp {
  if (!("anchor" in op)) return op;
  const anchored = { ...op, anchor: at(op.anchor) };
  return anchored.op === "set_list" && anchored.like !== undefined
    ? { ...anchored, like: at(anchored.like) }
    : anchored;
}

/** A change's own "@block" anchors as the save's "@change.block": a new list's, a new style's, a moved line's comment. */
export function pendingIn(op: DocOp, change: number): DocOp {
  return reanchored(op, (a) => a.replace(LOCAL, `@${change}.$1`) as AnchorId);
}

export const hasPending = (op: DocOp): boolean =>
  ("anchor" in op && isPending(op.anchor)) || (op.op === "set_list" && isPending(op.like));

/**
 * The anchor each new block took: `ops` are the operations sent, each with the change it came from, in the order of
 * the receipts' asked entries.
 */
export function mintedOf(
  ops: readonly { readonly op: DocOp; readonly change: number }[],
  receipts: readonly Applied[],
): Map<string, AnchorId> {
  const asked = receipts.flatMap((r) => r.asked);
  const out = new Map<string, AnchorId>();
  ops.forEach((x, i) => {
    if (x.op.op !== "insert_blocks") return;
    (asked[i]?.anchors ?? []).forEach((a, j) => out.set(`@${x.change}.${j}`, a));
  });
  return out;
}

/** A batch with each made block's anchor filled in; an anchor not yet made stays as written. */
export function resolved(batch: OpBatch, minted: ReadonlyMap<string, AnchorId>): OpBatch {
  const at = (a: AnchorId): AnchorId => minted.get(a) ?? a;
  return { ...batch, ops: batch.ops.map((op) => (hasPending(op) ? reanchored(op, at) : op)) };
}
