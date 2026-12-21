// What a style's first use says a line was before it, in a save's receipt: only a line the file held had a look then.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";

/** A style's first use, with what a line given it was before only where the file held the line before the save. */
export function heldPast(base: FolderBase, n: ReceiptNote): ReceiptNote {
  if (n.note !== "style_first_use") return n;
  const { was, align, others = [], ...use } = n;
  const lines = [...(was === undefined ? [] : [{ anchor: n.anchor, was }]), ...others];
  const [first, ...more] = lines.filter((l) => base.blocks.has(l.anchor));
  return first === undefined
    ? use
    : {
        ...use,
        ...first,
        ...(align === undefined ? {} : { align }),
        ...(more.length === 0 ? {} : { others: more }),
      };
}
