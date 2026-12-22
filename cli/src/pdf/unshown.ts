// The words on a PDF's pages that some readers leave blank or draw as other letters, said beside the pages' drawings,
// which show them as they should be.
import { readFileSync } from "node:fs";
import { pageFile, unshownFix, unshownSeen } from "@agentic-office/service/ao/pdf";
import { openObjects } from "@agentic-office/service/core/pdf/objects";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import { unshownIn } from "@agentic-office/service/core/pdf/words";
import type { Paths } from "@agentic-office/host/state";

/** A line for each font of each page of `pages`, from 1, with such words; none for a file that has none. */
export async function unshownLines(p: Paths, pages: readonly number[]): Promise<string[]> {
  const read = await openObjects(new Uint8Array(readFileSync(p.file)));
  if (!read.ok) return [];
  const [tree, find] = [pageTree(read.doc), unshownIn(read.doc)];
  return pages.flatMap((n) => {
    const node = tree[n - 1];
    const found = node === undefined ? [] : find(node);
    return found.map((u) => `Page ${n}: ${unshownSeen(u)}. ${unshownFix(pageFile(n, tree.length))}.`);
  });
}
