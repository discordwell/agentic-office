// One line change on a draft: shared groups the change would not keep whole are expanded first, then every holder
// rewrites its references, and a delete that would leave #REF! anywhere is refused before anything is written.
// Cells with a shared string that the delete takes leave the string table's count. The result is the next draft,
// read again.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import { StringTable } from "../sheet-write/index.ts";
import { expansionEdits } from "./expand.ts";
import { rewriteAll, type Rewritten } from "./holders.ts";
import { wouldBreak } from "./refusals.ts";
import { tablesGone } from "./tables-gone.ts";
import type { HolderBook, HolderChange } from "./types.ts";

export interface Stepped {
  readonly book: HolderBook;
  readonly edits: readonly PartEdit[];
  /** Parts written or taken out beside those of `edits`: a table that went whole. */
  readonly parts: readonly PartName[];
  readonly rewritten: Rewritten;
}

export const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** The edits laid on the draft and the draft read again. */
export function written(
  book: HolderBook,
  edits: readonly PartEdit[],
  what: string,
): HolderBook | RefusalReason {
  if (edits.length === 0) return book;
  const r = replaceParts(book.doc, edits);
  if (!r.ok) return fault(`${what}: ${r.refusal.reason}: ${r.refusal.detail}`);
  const m = readWorkbook(r.doc);
  return m.ok
    ? { doc: r.doc, model: m.model }
    : fault(`${what} reread: ${m.refusal.reason}: ${m.refusal.detail}`);
}

export function applyChange(
  given: HolderBook,
  c: HolderChange,
): Stepped | { readonly refused: RefusalReason } {
  const gone = tablesGone(given, c);
  if ("code" in gone) return { refused: gone };
  const { book } = gone;
  const expansion = expansionEdits(book, c);
  const expanded = written(book, expansion, "shared_expand");
  if ("code" in expanded) return { refused: expanded };
  let rw: Rewritten | { readonly refused: RefusalReason };
  try {
    rw = rewriteAll(expanded, c);
  } catch (error) {
    if (error instanceof RangeError) return { refused: fault(`holders: ${error.message}`) };
    throw error;
  }
  if ("refused" in rw) return rw;
  if (c.delta < 0 && rw.broken.length > 0 && c.breaks !== true) return { refused: wouldBreak(c, rw.broken) };
  const edits = [...rw.edits];
  if (rw.strings > 0) {
    const strings = new StringTable(expanded.doc, expanded.model);
    for (let i = 0; i < rw.strings; i++) strings.release();
    const e = strings.edit();
    if (e !== null) edits.push(e);
  }
  const next = written(expanded, edits, "line_write");
  if ("code" in next) return { refused: next };
  const cells = gone.cells.length === 0 ? rw.cells : [...gone.cells, ...rw.cells];
  return { book: next, edits: [...gone.edits, ...expansion, ...edits], parts: gone.parts, rewritten: { ...rw, cells } };
}
