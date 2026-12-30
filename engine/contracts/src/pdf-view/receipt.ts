// A PDF write's receipt as the model reads it: the outcome first and last, each field before and after with each copy
// the form shows of it, each box an earlier write sized that Preview cuts, what the tools computed and what they did
// not, the second layer, both readers' read-back, each signature, what is proven unchanged, and, when both readers
// read back every value and every box shows it whole, that nothing is left to verify by reading. In plain every field
// is named by its full name. Under a tight budget proven-unchanged surfaces go first, then notes, then before values;
// never the outcome, an anchor, a field's name and its value after, a computed or not-computed field, a signature, the
// read-back or the ledger line.
import type { PdfApplied } from "../pdf/receipt.ts";

/**
 * What a strict validator says of a signature once the file gains a note. pyHanko 0.38.2's default policy explains no
 * page's /Annots change and no new comment, so it rates any writer's added notes OTHER and fails the DocMDP check,
 * even under a certification that allows notes. The usage rights signature is no form field, and pyHanko checks it
 * only as a detached signature.
 */
export function annotatedRevision(kind: PdfApplied["signatures"][number]["kind"]): string | null {
  if (kind === "usage_rights") return null;
  return kind === "certification"
    ? "a strict validator (pyHanko 0.38) now reports this certification's modification check failed (level OTHER): it counts no added note as allowed, though the certification allows notes"
    : "a strict validator (pyHanko 0.38) now rates this revision a change beyond form filling (level OTHER): it counts no added note as allowed";
}
