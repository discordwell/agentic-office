// Where a PDF save's receipt says each line it wrote stands: a field's value at its fields.md line and a note at its
// notes.md line, each as the save leaves the file, and a value in a printed place at the line that wrote it. The
// receipt's lines and the dates it names (dates-said.ts) number a line the same way.
import type { PdfApplied } from "@agentic-office/contracts";
import type { NoteChange } from "@agentic-office/service/ao/pdf";
import type { SaveFacts } from "./receipt.ts";

/** A line of a file, or the file alone where no line holds it. */
const lineIn = (file: string, line: number | null): string =>
  `${file}${line === null ? "" : ` line ${line}`}`;

/** The fields.md line of a field or a printed place, as the save leaves the file. */
export const fieldAt = (f: SaveFacts, anchor: string): string =>
  lineIn("fields.md", f.lineOf("fields.md", anchor));

/** The notes.md line of a note, as the save leaves the file. */
export const noteAt = (f: SaveFacts, anchor: string): string =>
  lineIn("notes.md", f.lineOf("notes.md", anchor));

/** The printed place a line writes a value in: a fields.md line's own, or the one a notes.md line names. */
export function placeOf(f: SaveFacts, s: NoteChange | undefined): string | null {
  const field = s?.item.field;
  if (s === undefined || s.place !== null || field === undefined) return s?.place ?? null;
  return f.entries.some((e) => e.anchor === field && e.place !== undefined) ? field : null;
}

/** The line a value in a printed place came from: its fields.md line, or the notes.md line that names the place. */
export const placeAt = (f: SaveFacts, anchor: string, s: NoteChange | undefined): string =>
  s === undefined || s.file === "fields.md" ? fieldAt(f, anchor) : lineIn("notes.md", s.line);

/** The line that wrote the value of a printed place, named by its anchor. */
export const sentIn = (f: SaveFacts, anchor: string): NoteChange | undefined =>
  f.notes.sent.find((s) => placeOf(f, s) === anchor);

/**
 * The line each note the save wrote answers: a value in a printed place by the place's anchor, a change or a removal
 * by the note's, a new note or reply in its turn. The notes come back in the file's order, not the lines'.
 */
export function sentFor(f: SaveFacts, a: PdfApplied): (NoteChange | undefined)[] {
  const sent = f.notes.sent;
  const fresh = sent.filter(
    (s) => placeOf(f, s) === null && s.item.note !== undefined && s.item.change === undefined,
  );
  let k = 0;
  return a.annotations.map((n) => {
    const on = /^\{([^}\s]+)\}/u.exec(n.on ?? "")?.[1];
    const byPlace = on === undefined ? undefined : sentIn(f, on);
    const byNote = sent.find((s) => s.item.change === n.anchor || s.item.remove === n.anchor);
    const added = n.change === "added" || n.change === "replied";
    return byPlace ?? byNote ?? (added ? fresh[k++] : undefined);
  });
}

/** The values and the notes' words the save wrote, each at the line the receipt names it by. */
export function wroteAt(f: SaveFacts): { readonly at: string; readonly text: string }[] {
  const a = f.notes.applied;
  const sents = a === null ? [] : sentFor(f, a);
  const at = (s: NoteChange): string => {
    const place = placeOf(f, s);
    if (place !== null) return placeAt(f, place, s);
    const n = a?.annotations[sents.indexOf(s)];
    return n === undefined ? lineIn(s.file, s.line) : noteAt(f, n.anchor);
  };
  return [
    ...f.fills.sent.map((x) => ({ at: fieldAt(f, x.entry.anchor), text: x.text })),
    ...f.notes.sent.flatMap((s) =>
      s.item.note === undefined ? [] : [{ at: at(s), text: s.item.note }],
    ),
  ];
}
