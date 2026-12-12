// notes.md's lines: the file's notes and marks, one a line, after the forms that add one. A note of the agent's own, a
// sticky note or a printed note under its author's name, is changed by its text and removed with its line; another's
// is read only. A new line is a new note, on a field by its anchor or at quoted words of a page, as an icon or,
// starting `printed`, as text on the page; `reply on` answers a note in its thread. A `stamp` line, after the notes, is
// text printed on pages as part of them (stamps.ts). The engine writes no highlight, so none is offered.
import type { NoteLine, PdfAnnotateItem, PdfProjection } from "@agentic-office/contracts";
import { stampEntries, type StampEntry } from "./stamps.ts";

/** One note as notes.md lays it out. */
export interface NoteEntry {
  readonly anchor: string;
  readonly page: number;
  /** `{anchor} page 1, note on..., by Agent:`: what a line must keep for its text to be read. */
  readonly prefix: string;
  readonly text: string;
  /** A note ao wrote, which a save may change or remove. */
  readonly mine: boolean;
}

export const noteLine = (n: Pick<NoteEntry, "prefix" | "text">): string =>
  n.text === "" ? n.prefix : `${n.prefix} ${n.text}`;

// A viewer's loose mark lies over the page: anyone can move or delete it, and what it covers stays in the file.
const KIND: Partial<Record<NoteLine["kind"], string>> = {
  free_text: "printed note",
  ink: "loose drawing (anyone can move or delete it)",
  shape: "loose shape (anyone can move or delete it)",
  stamp: "loose stamp (anyone can move or delete it)",
  file: "attached file",
};

function where(n: NoteLine): string {
  if (n.replyTo !== null) return ` replying to {${n.replyTo}}`;
  if (n.field !== null) return ` on {${n.field.anchor}} ${n.field.name}`;
  if (n.box !== null) return ` on the black box {${n.box}}`;
  return n.on === null ? "" : ` ${n.after ? "after" : "on"} "${n.on}"`;
}

/**
 * A note ao wrote is the agent's, whatever name it is signed with, as the file tells it, so a note left unsigned or
 * written before a close without --author stays the agent's to change.
 */
export function noteEntry(n: NoteLine): NoteEntry {
  const mine = (n.kind === "note" || n.kind === "free_text") && n.ours;
  const by = n.author === null ? "" : mine ? `, written by ao as ${n.author}` : `, by ${n.author}`;
  const date = n.date === null ? "" : `, ${n.date.slice(0, 10)}`;
  const kind = KIND[n.kind] ?? n.kind;
  const prefix = `{${n.anchor}} page ${n.page}, ${kind}${where(n)}${by}${date}${mine ? "" : " (read only)"}:`;
  return {
    anchor: n.anchor,
    page: n.page,
    prefix,
    text: (n.text ?? "").replace(/\r\n?|\n/gu, " "),
    mine,
  };
}

export const NOTE_FORMS: readonly string[] = [
  "# Add a note: `on {anchor}: text` puts it on that field of fields.md, black box of pages/NN.md or note here;",
  '# `on page 3 "words": text` puts it at those words, copied from pages/03.md (`"words" #2`: their second place);',
  '# `on page 3 after "words": text` marks the place just after them, where words were taken out or go in;',
  "# `on page 3: text` at the top of a page with no words to quote, `on page 3, 40% down: text` lower.",
  "# A note is an icon whose text opens on screen; a line starting `printed ` (`printed on {anchor}: text`) prints it",
  "# beside what it marks, for pages read on paper, its text never cut to fit. `reply on {anchor}: text` answers it.",
  // General advice: a note read in a list of comments, away from its page, still says what to change.
  "# A note asking for a change stands alone: names the section, quotes the words, gives the new text.",
  // The words the user gave are the note; what ao adds only frames them.
  "# Words the request gives for a note go in it whole; yours may come before them, never in their place.",
  "# Change a note of yours by its text; delete its line to remove it. (read only) marks another's.",
  '# A save\'s `--author "<name>"` signs new notes as the person you work for. Without it, none.',
  "# `stamp on pages 7-10, bottom left: TEXT` prints TEXT on those pages as part of the page, at a corner, an edge's",
  "# middle or the centre; `, N pt` sets its size (10 if none), `, numbered` counts the number TEXT ends with up a page.",
  "# The file's stamps are listed in that form: change a line to change its stamp, delete it to take the stamp out.",
];

/**
 * notes.md whole, its note entries in line order and its stamps after them; a note written in a printed place is that
 * place's value in fields.md.
 */
export function notesFile(
  name: string,
  x: PdfProjection,
): { text: string; entries: NoteEntry[]; stamps: StampEntry[] } {
  const places = new Set(x.pages.flatMap((p) => (p.places ?? []).map((q) => q.anchor)));
  const entries = x.notes
    .filter((n) => n.field === null || !places.has(n.field.anchor))
    .map(noteEntry);
  const stamps = stampEntries(x);
  const none = entries.length + stamps.length === 0;
  const head = `# The notes and marks of ${name}, one a line${none ? ": none yet" : ""}.`;
  const lines = [head, ...NOTE_FORMS, ...entries.map(noteLine), ...stamps.map((s) => s.line)];
  return { text: `${lines.join("\n")}\n`, entries, stamps };
}

/** A new note's line as an annotate item, or null when the line is not in either form. */
export function newNote(line: string): PdfAnnotateItem | null {
  const reply = /^reply on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u.exec(line);
  if (reply !== null) return { reply: reply[1] ?? "", note: reply[2] ?? "" };
  const printed = /^printed\s+/u.exec(line);
  const rest = printed === null ? line : line.slice(printed[0].length);
  const kind = printed === null ? {} : { printed: true };
  const field = /^on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u.exec(rest);
  if (field !== null) return { note: field[2] ?? "", field: field[1] ?? "", ...kind };
  // A page with no words to quote, as a scan: its top, or a share of the way down.
  const spot = /^on page (\d+)(?:,? (\d{1,3})% down)?:\s*(.+)$/u.exec(rest);
  if (spot !== null && Number(spot[2] ?? "0") <= 100)
    return {
      note: spot[3] ?? "",
      spot: { page: spot[1] ?? "", down: Number(spot[2] ?? "0") / 100 },
      ...kind,
    };
  return quotedNote(rest, kind);
}

/** A note at quoted words of a page; `after "words"` marks the place just after them. */
function quotedNote(rest: string, kind: { readonly printed?: boolean }): PdfAnnotateItem | null {
  const at = /^on page (\d+) (after )?"(.+?)"(?: #(\d+))?:\s*(.+)$/u.exec(rest);
  if (at === null) return null;
  const occurrence = at[4] === undefined ? {} : { occurrence: Number(at[4]) };
  return {
    note: at[5] ?? "",
    at: { text: at[3] ?? "", page: at[1] ?? "", ...occurrence },
    ...(at[2] === undefined ? {} : { after: true }),
    ...kind,
  };
}
