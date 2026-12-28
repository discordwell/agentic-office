// cut: some lines of a Word file as a small one, whole, with where each of them stands in the long one.
import { cutDocument, type CutPlace } from "@agentic-office/service/core";
import { openedFile } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import { linesOf } from "../session.ts";
import type { Cut, Note, Place, Refusal, Refused } from "../types.ts";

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
  const { bytes, places, lists, notesApart } = made;
  const notes: Note[] = notesApart ? [{ code: "note_numbers", line: null, said: "Notes stand between two that the cut has, so those after the first of them have other numbers in it." }] : [];
  const starts = startsOf(layout);
  return {
    ok: true,
    format: "word",
    file: bytes,
    places: { of: open.hash, blocks: places.flatMap((p) => placeOf(p, starts)), lists: lists.map((l) => ({ list: l.numId, of: l.from })) },
    notes,
  };
}

/** The lines of each part by the number of their paragraph, the first of each. */
function startsOf({ lines }: Layout): (partName: string, at: number, count: number) => Laid | undefined {
  const by = new Map<string, Laid>();
  for (const l of lines) if (!by.has(`${l.partName} ${l.at}`)) by.set(`${l.partName} ${l.at}`, l);
  return (partName, at, count) => {
    for (let k = at; k < at + Math.max(1, count); k++) {
      const l = by.get(`${partName} ${k}`);
      if (l !== undefined) return l;
    }
    return undefined;
  };
}

function placeOf({ part, at, cutAt, count }: CutPlace, lineAt: ReturnType<typeof startsOf>): Place[] {
  const line = lineAt(part, at, count);
  return line === undefined ? [] : [{ line: line.line, partName: part, at, cutAt, count }];
}
