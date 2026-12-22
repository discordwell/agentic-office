// Whose name a workbook's new notes carry where their lines name nobody, as the saved file holds it, and how a note is
// signed with another name where it is ao's own.
import { mapped, linesMoved, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { AO_AUTHOR } from "@agentic-office/host/host";
import { parseA1 } from "@agentic-office/types";
import { placedAt } from "./again.ts";

type NoteEdit = Extract<SheetEdit, { kind: "note" }>;

/** Whether the edit adds a note whose line names no author. */
const unsigned = (e: SheetEdit): e is NoteEdit =>
  e.kind === "note" && e.text !== null && e.from.before === "" && e.author === undefined;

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

/** The receipt's line on the notes ao signed with its own name, and how they take a person's. */
export function signedByAo(
  written: readonly SheetEdit[],
  after: WorkbookModel,
  named: (sheet: string) => string,
): string[] {
  const own = written.filter(unsigned).filter((e) => signerOf(e, written, after, named) === AO_AUTHOR);
  const [one] = own;
  if (one === undefined) return [];
  const [which, theirs] =
    own.length === 1 ? [`the new note on ${one.at} is`, "its line names"] : [`${own.length} new notes are`, "their lines name"];
  return [
    `${which} signed "${AO_AUTHOR}", as ${theirs} nobody: to sign one as the person you work for, remove its line, save, and add it again as \`note on ${one.at} by <name>: ...\`; a save's --author "<name>" signs every new note whose line names nobody`,
  ];
}
