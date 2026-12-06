// planFolder: the diff's changes as the core's operations in batches cut by the rules of cut.ts, batch k on the
// folder's draft plus k, and for each change the operations it became, as their indexes in the batches flattened.
// Only operations in FolderSwitches.expressible reach it: the diff refused the rest. `done`: the operations the
// trial found already in effect (trial.ts), left out.
import type { OpBatch } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderSwitches,
} from "@agentic-office/contracts/folder";
import type { DocOp } from "@agentic-office/types";
import { cutBatches } from "./cut.ts";
import { opsOf, type Saved } from "./ops.ts";

export { CUTS, cutOf, type Cut } from "./cut.ts";
export { lineOf, opLines } from "./lines.ts";
export { expectOf, firstWords, type Saved } from "./ops.ts";
export { hasPending, mintedOf, resolved } from "./pending.ts";

export interface FolderPlan {
  readonly batches: readonly OpBatch[];
  readonly byChange: readonly (readonly number[])[];
}

export function planFolder(
  changes: readonly FolderChange[],
  base: FolderBase,
  sw: FolderSwitches,
  saved: Saved | null = null,
  done: (change: number, op: DocOp) => boolean = () => false,
): FolderPlan {
  const revertable = sw.expressible.has("revert_ops");
  const ops: DocOp[] = [];
  const from: number[] = [];
  changes.forEach((c, k) => {
    for (const op of opsOf(base, c, saved, revertable, k)) {
      if (done(k, op)) continue;
      ops.push(op);
      from.push(k);
    }
  });
  const { batches, placed } = cutBatches(ops, base.draft);
  const byChange = changes.map((_, k) =>
    from.flatMap((c, i) => (c === k ? [placed[i] ?? -1] : [])),
  );
  return { batches, byChange };
}
