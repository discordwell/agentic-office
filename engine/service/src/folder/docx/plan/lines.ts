// The OpId to line map of a save (SaveResult.lines, a list, since the result crosses a socket): each operation
// the receipts name, with the line of the change it came from, so a refusal, a mismatch or a receipt line names the
// folder's line and not only the anchor.
import type { Applied } from "@agentic-office/contracts";
import type { FolderChange, LineAt, OpLine } from "@agentic-office/contracts/folder";

/** The line a change stands for: its own, the first of an insert's, or a deletion's line in the base. */
export function lineOf(c: FolderChange): LineAt {
  if (c.c === "inserted") return c.at[0] ?? { file: "", line: 1 };
  if (c.c === "deleted") return c.was[0] ?? { file: "", line: 1 };
  return c.at;
}

/** Each op of the receipts, in batch order, with its change's line; `byChange` is planFolder's. */
export function opLines(
  changes: readonly FolderChange[],
  byChange: readonly (readonly number[])[],
  receipts: readonly Applied[],
): OpLine[] {
  const ids = receipts.flatMap((r) => r.asked.map((a) => a.op));
  return byChange.flatMap((ops, c) => {
    const change = changes[c];
    if (change === undefined) return [];
    return ops.flatMap((k) => {
      const op = ids[k];
      return op === undefined ? [] : [{ op, at: lineOf(change) }];
    });
  });
}
