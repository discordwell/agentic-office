// Whose name a workbook's new notes carry where their lines name nobody, as the saved file holds it.
import { mapped, linesMoved, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { parseA1 } from "@agentic-office/types";
import { placedAt } from "@agentic-office/service/folder/xlsx";

type NoteEdit = Extract<SheetEdit, { kind: "note" }>;

/** Whether the edit adds a note whose line names no author. */
const unsigned = (e: SheetEdit): e is NoteEdit =>
  e.kind === "note" && e.link !== true && e.text !== null && e.from.before === "" && e.author === undefined;

/** The author of the note the edit added, by its cell as the file now numbers it; null where the file holds none. */
export function signerOf(
  e: SheetEdit,
  written: readonly SheetEdit[],
  after: WorkbookModel,
  named: (sheet: string) => string,
): string | null {
  if (!unsigned(e)) return null;
  const moves = linesMoved(written, e.sheet);
  const p = parseA1(e.under === undefined ? e.at : (placedAt(e, moves) ?? ""));
  if (!p.ok) return null;
  const [row, col] =
    e.under === undefined
      ? [mapped(p.range.top, "rows", moves), mapped(p.range.left, "cols", moves)]
      : [p.range.top, p.range.left];
  const notes = after.sheets.find((s) => s.name === named(e.sheet))?.notes ?? [];
  const author = notes.find((n) => n.at.row === row && n.at.col === col)?.author ?? "";
  return author === "" ? null : author;
}
