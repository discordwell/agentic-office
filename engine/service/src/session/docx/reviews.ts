// The blocks each review of a batch changed. Reviews share a batch (core/ops/review.ts applyReviews), and an
// accepted insertion leaves its block's text as it was, so a review's blocks are those its effect names and those
// that show the revisions it chose; the batch's one review takes every block that differs, as before.
import type { DocState, OpEffect } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { Difference } from "../../core/checks/index.ts";
import { registryOf } from "../../core/revisions/registry/index.ts";

export function reviewDiffs(
  ops: readonly DocOp[],
  firstOp: number,
  before: DocState,
  diffs: readonly Difference[],
  effect: OpEffect,
): (k: number) => readonly Difference[] {
  if (ops.filter((op) => op.op === "review_revisions").length <= 1) return () => diffs;
  const reg = registryOf(before);
  return (k) => {
    const op = ops[k];
    if (op?.op !== "review_revisions") return diffs;
    const keys = op.select.by === "keys" ? op.select.keys : [];
    const shows = new Set(
      keys.flatMap((key): AnchorId[] => {
        const a = reg.byKey.get(key)?.anchor;
        return a === undefined || a === null ? [] : [a];
      }),
    );
    const id = firstOp + k;
    const named = [...effect.changed, ...effect.deleted, ...effect.inserted];
    const own = new Set(named.filter((e) => e.op === id).map((e) => e.anchor));
    return diffs.filter((d) => shows.has(d.anchor) || own.has(d.anchor));
  };
}
