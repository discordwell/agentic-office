// The header and footer lines that left the view with a deleted section break (core/ops/drop.ts): the break's own line is
// all the agent deleted, so the read-back leaves them out and the receipt says which words left the file's pages.
import type { Applied, ChangedUnit } from "@agentic-office/contracts";
import type { ChangeLine, FolderBase } from "@agentic-office/contracts/folder";
import { HEADER_FOOTER_FILE } from "../docx/parse/file.ts";
import { textWas } from "./lines.ts";

type Gone = Extract<ChangedUnit, { readonly change: "deleted" }>;

/** The header and footer blocks a delete took that no operation named: one that did deletes or moves its own line. */
export function unshownIn(base: FolderBase, receipts: readonly Applied[]): Gone[] {
  return receipts.flatMap((r) => {
    if (!r.asked.some((x) => x.kind === "delete_blocks")) return [];
    const named = new Set(r.asked.flatMap((x) => x.anchors));
    return r.changed.filter(
      (u): u is Gone =>
        u.change === "deleted" && !named.has(u.anchor) && base.blocks.get(u.anchor)?.at.file === HEADER_FOOTER_FILE,
    );
  });
}

/** A line for each that showed something: a table's rows, each with its cells' words. */
export function unshownLines(base: FolderBase, receipts: readonly Applied[]): ChangeLine[] {
  return unshownIn(base, receipts).flatMap(({ anchor }): ChangeLine[] => {
    const b = base.blocks.get(anchor);
    const text = textWas(base, anchor);
    if (b === undefined || b.block.kind === "table" || text.trim() === "") return [];
    if ("inCell" in b.block && b.block.inCell !== null) return [];
    return [{ k: "deleted", at: b.at, anchor, text, objects: [], unshown: true }];
  });
}
