// cut: some lines of a Word file as a small one, whole, with where each of them stands in the long one.
import { cutDocument, type Standing } from "@agentic-office/service/core";
import { openedFile } from "../file.ts";
import { linesOf } from "../session.ts";
import type { Cut, Note, Places, Refusal, Refused } from "../types.ts";

/** Where a small file stands in the one with this hash, as plain data. */
export const placesOf = (of: string, { blocks, lists, sections, renamed, beside }: Standing): Places => ({
  of,
  blocks: blocks.map(({ part, at, cutAt, count }) => ({ partName: part, at, cutAt, count })),
  lists: lists.map((l) => ({ list: l.numId, of: l.from })),
  sections,
  ...(renamed.length === 0 ? {} : { renamed }),
  beside: beside.map(({ part, at, para, words }) => ({ partName: part, at, para, words })),
});

/**
 * A small, whole .docx of these lines, by the names `read` gives them: they look and read as in the long file, and keep
 * their numbers, notes, comments, tracked changes, pictures and paper. A row comes with its table round it, a table with
 * its rows, and a note with the lines its mark is on.
 */
export async function cut(file: Uint8Array, lines: readonly string[]): Promise<Cut | Refused> {
  const refuse = (refused: Refusal): Refused => ({ ok: false, refused: [refused] });
  if (!Array.isArray(lines) || lines.length === 0) return refuse({ edit: null, code: "lines_missing", said: "`lines` is a list of the names of lines, one or more, as `read` gives them." });
  const opened = openedFile(file);
  if (!opened.ok) return refuse(opened.refused);
  const { open, doc } = opened.file;
  const layout = await linesOf(opened.file);
  const byName = new Map(layout.lines.map((l) => [l.line as string, l] as const));
  const unknown = lines.flatMap((name, edit): Refusal[] => (byName.has(name) ? [] : [{ edit, code: "line_unknown", said: `The file has no line ${name}.` }]));
  if (unknown.length > 0) return { ok: false, refused: unknown };
  const made = cutDocument(doc, lines.flatMap((name) => byName.get(name) ?? []));
  if (!made.ok) return refuse({ edit: null, code: "check_failed", said: `The lines do not make a file that opens: ${made.refusal.detail}. That is a fault of ao and not of the lines.` });
  const { bytes, places, lists, sections, beside, notesApart } = made;
  const notes: Note[] = notesApart ? [{ code: "note_numbers", line: null, said: "Notes stand between two that the cut has, so those after the first of them have other numbers in it." }] : [];
  return {
    ok: true,
    format: "word",
    file: bytes,
    places: placesOf(open.hash, { blocks: places, lists, sections, renamed: [], beside }),
    notes,
  };
}
