// A new comment on words a reject in the same save brings back: its words are struck as the line read them, so before
// the reviews the core would put it on struck words, a kept word beside them taken in (core/comments/struck.ts), which
// the reject then leaves kept. It goes after the reviews instead (cut.ts "restored"), on the words as the file then
// holds them. Every other comment goes before them, on the words as the line showed them.
import type { FolderBase } from "@agentic-office/contracts/folder";
import type { DocOp } from "@agentic-office/types";

/** The indexes of the new comments whose words the line lacks and a reject of the save brings back to their block. */
export function restoredComments(ops: readonly DocOp[], base: FolderBase): Set<number> {
  const rejected = new Set(
    ops.flatMap((op) =>
      op.op === "review_revisions" && op.choice === "reject" && op.select.by === "keys"
        ? op.select.keys
        : [],
    ),
  );
  const out = new Set<number>();
  if (rejected.size === 0) return out;
  ops.forEach((op, i) => {
    if (op.op !== "add_comment") return;
    const b = base.blocks.get(op.anchor)?.block;
    if (b === undefined || !("text" in b) || b.text.includes(op.expect)) return;
    if (b.pending.some((p) => p.kind === "deletion" && rejected.has(p.key))) out.add(i);
  });
  return out;
}
