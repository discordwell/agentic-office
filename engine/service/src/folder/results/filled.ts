// The look of words typed into an empty cell, told on the line that says the words: a blank form filled in would else be
// two lines a cell in the receipt, its words and the font and size they took from the cells around them.
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";

/** Whether an op sets the look of all the words a cell that was empty now holds. */
const setsAll = (base: FolderBase, op: DocOp, words: string): boolean => {
  if (op.op !== "format_runs" || op.clear === true) return false;
  if (op.expect !== undefined && op.expect !== words) return false;
  const cell = base.blocks.get(op.anchor)?.block;
  return cell !== undefined && "text" in cell && cell.inCell !== null && cell.text === "";
};

/**
 * Each format change of those `done` that sets the look of the words another of them typed into an empty cell, by its
 * index, with the cell; its line's words go on that one's line.
 */
export function filledLooks(
  base: FolderBase,
  changes: readonly FolderChange[],
  done: (k: number) => boolean,
): ReadonlyMap<number, AnchorId> {
  const typed = new Map(
    changes.flatMap((c, k) => (c.c === "text" && done(k) ? [[c.anchor, c.after] as const] : [])),
  );
  return new Map(
    changes.flatMap((c, k) => {
      const words = c.c === "format" && done(k) ? typed.get(c.anchor) : undefined;
      return c.c === "format" && words !== undefined && c.ops.length > 0 && c.ops.every((op) => setsAll(base, op, words))
        ? [[k, c.anchor] as const]
        : [];
    }),
  );
}
