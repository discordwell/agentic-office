// An insert of paragraphs after it takes it away in the same write: the batch's rule (core/ops/plan.ts, endsAlone)
// deletes a last paragraph that an insert after it follows. The batch depends only on the input, so a resend keeps
// its key.
import type { OpBatch, WriteTool } from "@agentic-office/contracts";
import type { WordView } from "./types.ts";

export function withoutStarter(view: WordView, tool: WriteTool, batch: OpBatch): OpBatch {
  const starter = view.state.starter;
  const op = batch.ops[0];
  const paragraphs =
    op?.op === "insert_blocks" &&
    op.where === "after" &&
    op.anchor === starter &&
    op.blocks.every((b) => b.cells === undefined && b.rows === undefined);
  if (tool !== "doc.insert" || starter === undefined || !paragraphs) return batch;
  return {
    ...batch,
    ops: [...batch.ops, { op: "delete_blocks", targets: [{ anchor: starter, expect: "" }] }],
  };
}
