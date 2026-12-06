// sheet.format's `notes` as a set_notes op: each note on one cell, named in draft `base` on the call's sheet unless
// it names another; its text, or null to delete it, and the expect a cell with a note needs.
import type { NoteInput, RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import type { SetNotes } from "@agentic-office/types";
import { addressOf, sheetFor, type CallSheet } from "./names.ts";
import type { SheetView } from "./types.ts";

export function notesOp(
  view: SheetView,
  input: readonly NoteInput[],
  call: CallSheet,
  notes: SheetReceiptNote[],
): SetNotes | RefusalReason {
  const sheet = sheetFor(view, null, call, notes);
  if (typeof sheet !== "number") return sheet;
  const items: SetNotes["items"][number][] = [];
  for (const [i, n] of input.entries()) {
    const a = addressOf(view, n.at, call, `notes[${i}].at`, notes);
    if ("code" in a) return a;
    const r = a.range;
    if (r.sheet !== sheet)
      return {
        code: "invalid_input",
        issues: [
          {
            path: `notes[${i}].at`,
            problem: `${n.at} is on another sheet; a call's notes are on its sheet`,
            expected: "one sheet.format call per sheet",
            didYouMean: null,
          },
        ],
      };
    if (r.top !== r.bottom || r.left !== r.right)
      return {
        code: "invalid_input",
        issues: [
          {
            path: `notes[${i}].at`,
            problem: `${n.at} is a range; a note is on one cell`,
            expected: "one cell, such as B4",
            didYouMean: null,
          },
        ],
      };
    items.push({
      at: { sheet: r.sheet, row: r.top, col: r.left },
      text: n.text,
      ...(n.expect === undefined ? {} : { expect: n.expect }),
    });
  }
  return { op: "set_notes", sheet, items };
}
