// Orphaned shared strings at the turn's save: each entry a cell read at the base, or the turn appended,
// that no cell reads in the draft is blanked in place, so text the user removed leaves the file and no index moves.
// Only at the save, never at a write, so doc.revert stays exact; a string another cell reads stays.
import { replaceParts } from "../../core/opc/index.ts";
import { blankOrphanStrings } from "../../core/sheet-write/index.ts";
import { readWorkbook } from "../../core/sml/index.ts";
import { numberedAs } from "./classes.ts";
import type { SheetState, SheetView } from "./types.ts";

/** The draft with the turn's orphaned strings blanked, or null when it orphaned none. */
export function withOrphansBlanked(view: SheetView): SheetState | null {
  const edit = blankOrphanStrings(view.base, view.state);
  if (edit === null) return null;
  const r = replaceParts(view.state.doc, [edit]);
  if (!r.ok) return null;
  const m = readWorkbook(r.doc);
  if (!m.ok) return null;
  return { ...view.state, doc: r.doc, model: numberedAs(m.model, view.state.model.styles) };
}
