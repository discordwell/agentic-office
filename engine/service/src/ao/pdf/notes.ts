// notes.md's lines: the file's notes and marks, one a line, after the forms that add one. A note of the agent's own, a
// sticky note, a printed note or marked words under its author's name, is changed by its text and removed with its
// line; another's is read only. A new line is a new note: at quoted words of a page, those words highlighted, or
// underlined, with its text on the mark; on a field, a box or a place on a page, or starting `icon`, an icon; starting
// `printed`, text on the page, in blue. An ink after the first word, `highlight in green`, colours any of them by what
// its note finds; a note of ours shows its ink after its kind, where a line changes it. `reply on` answers a note in
// its thread. A `stamp` line, after the notes, is text printed on pages as part of them (stamps.ts).
import type { NoteLine, PdfAnnotateItem, PdfProjection } from "@agentic-office/contracts";
import type { NoteInk } from "@agentic-office/types";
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
  /**
   * A note of ours that takes an ink: where in the prefix its ink words stand, after its kind, and its ink, null for
   * its kind's own colour; a line may name another there (diff.ts).
   */
  readonly ink?: { readonly at: number; readonly ink: NoteInk | null };
  /** The name it is signed with, which `remove notes by "Name"` names (diff.ts). */
  readonly author?: string;
  /** The note it answers, which goes on answering it only while it stays. */
  readonly replyTo?: string;
}

/** The kinds of note whose colour a line names: a mark, an icon, a printed note. */
const INKED: ReadonlySet<NoteLine["kind"]> = new Set([
  "note",
  "free_text",
  "highlight",
  "underline",
]);

/** The words that name an ink after a note's kind, as a new note's first word takes them. */
export const inkWords = (ink: NoteInk | null): string => (ink === null ? "" : ` in ${ink}`);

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

/** The kinds of note ao writes, whose text a line of its own changes. */
const OWN_KINDS: ReadonlySet<NoteLine["kind"]> = new Set([
  "note",
  "free_text",
  "highlight",
  "underline",
]);

/** The kinds that mark the words their quads cover (ISO 32000-1 12.5.6.10): a reply of one keeps its words. */
const MARKS: ReadonlySet<NoteLine["kind"]> = new Set([
  "highlight",
  "underline",
  "squiggly",
  "strikeout",
]);

function where(n: NoteLine, all: readonly NoteLine[]): string {
  if (n.replyTo !== null)
    return ` replying to {${n.replyTo}}${MARKS.has(n.kind) && n.on !== null ? ` on "${n.on}"` : ""}`;
  if (n.kind === "caret") return caretWhere(n, all);
  if (n.field !== null) return ` on {${n.field.anchor}} ${n.field.name}`;
  if (n.box !== null) return ` on the black box {${n.box}}`;
  if (n.place !== null) return n.place.level === null ? "" : ` level with "${n.place.level}"`;
  return n.on === null ? "" : ` ${n.after ? "after" : "on"} "${n.on}"`;
}

/**
 * A caret marks where its text goes in: in place of the words a strikeout that makes one change with it strikes (a
 * reviewer's replacement, ISO 32000-1 12.5.6.2 Group), else between the words on each side of its point.
 */
function caretWhere(n: NoteLine, all: readonly NoteLine[]): string {
  const struck = all.filter(
    (s) => s.replyTo === n.anchor && s.group && s.kind === "strikeout" && s.on !== null,
  );
  if (struck.length > 0) {
    const by = struck.map((s) => `{${s.anchor}}`).join(", ");
    return ` replacing "${struck.map((s) => s.on).join(" ")}" struck out by ${by}`;
  }
  const p = n.point;
  if (p === null) return "";
  const after = p.before === "" ? [] : [` after "${p.before}"`];
  const before = p.after === "" ? [] : [` before "${p.after}"`];
  return [...after, ...before].join(",");
}

/**
 * A note ao wrote is the agent's, whatever name it is signed with, as the file tells it, so a note left unsigned or
 * written before a close without --author stays the agent's to change.
 */
export function noteEntry(n: NoteLine, all: readonly NoteLine[]): NoteEntry {
  const mine = OWN_KINDS.has(n.kind) && n.ours;
  const by = mine
    ? n.author === null
      ? ""
      : `, written by ao as ${n.author}`
    : `, by ${n.author ?? "no named author"}`;
  const date = n.date === null ? "" : `, ${n.date.slice(0, 10)}`;
  // A note level with no words is placed as a new one's line places it: `page 3, 40% down`.
  const down = n.place?.level === null ? `, ${n.place.percent}% down` : "";
  const head = `{${n.anchor}} page ${n.page}${down}, ${KIND[n.kind] ?? n.kind}`;
  const inked = mine && INKED.has(n.kind) && n.replyTo === null;
  const prefix = `${head}${inked ? inkWords(n.ink) : ""}${where(n, all)}${by}${date}${mine ? "" : " (read only)"}:`;
  return {
    anchor: n.anchor,
    page: n.page,
    prefix,
    text: (n.text ?? "").replace(/\r\n?|\n/gu, " "),
    mine,
    ...(inked ? { ink: { at: head.length, ink: n.ink } } : {}),
    ...(n.author === null ? {} : { author: n.author }),
    ...(n.replyTo === null ? {} : { replyTo: n.replyTo }),
  };
}

export const NOTE_FORMS: readonly string[] = [
  "# Add a note: `on {anchor}: text` puts an icon on that field, black box or note;",
  // A note about particular words marks them, so a reader on screen sees which; an icon alone is for an area.
  '# `on page 3 "words": text` highlights those words of pages/03.md, its text on the mark; `underline on ...`',
  "# underlines them; `icon on ...` puts an icon by them, for an area.",
  '# `on page 3 after "words": text` marks the place after them, where words went out or go in;',
  "# `on page 3: text` at the top of a page with no words, `on page 3, 40% down: text` lower.",
  // A pop-up prints nowhere: what the file's reader must see is printed, whatever the file holds. A note copied into a
  // calendar or a list is read without its page, so it carries what each entry needs.
  "# A note on a printout, a form or contract to send, or one a reader needs: `printed ` prints it",
  "# beside what it marks, for pages read on paper, its text never cut to fit. A highlight's or icon's text is a pop-up",
  "# on screen only. A note's dates or actions to copy each carry their amount and condition; leave out what does not apply.",
  // General advice: a reader finds a finding's notes, or their own, by their colour; red reads as a warning.
  "# An ink after the first word (`highlight in green `; red, blue, purple, orange) says what",
  "# it finds or whom it is for; red warns; printed's own is blue. A note about a figure marks that figure,",
  "# not its row's label; one about a sum or a group marks each part, a line each.",
  // General advice: a note read in a list of comments, away from its page, still says what to change.
  "# A note asking for a change stands alone: names the section, quotes the words, gives the new text.",
  // The words the user gave are the note; what ao adds only frames them.
  "# Words the request gives for a note go in it whole; yours may come before them, never in their place.",
  "# Change a note of yours by its text, its ink after its kind as its finding changes; delete its line to",
  "# remove it. (read only) marks another's, which `remove {anchor}` or `remove notes by \"Name\"` removes;",
  "# `reply on {anchor}: text` answers one.",
  '# A save\'s `--author "<name>"` signs new notes as the person you work for.',
  "# `stamp on pages 7-10, bottom left: TEXT` prints TEXT as part of those pages, at a corner, an edge's middle or the",
  "# centre; `, N pt` sets its size, `, numbered` counts up the number TEXT ends with. Edit or delete its line to",
  "# change or remove it.",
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
    .map((n) => noteEntry(n, x.notes));
  const stamps = stampEntries(x);
  const none = entries.length + stamps.length === 0;
  const head = `# The notes and marks of ${name}, one a line${none ? ": none yet" : ""}.`;
  const lines = [head, ...NOTE_FORMS, ...entries.map(noteLine), ...stamps.map((s) => s.line)];
  return { text: `${lines.join("\n")}\n`, entries, stamps };
}

/** How a new note's line asks it shown: printed on the page, its words highlighted or underlined, or an icon. */
type Shown = "printed" | "highlight" | "underline" | "icon" | null;

/** A new note's line as an annotate item, or null when the line is not in any form. */
export function newNote(line: string): PdfAnnotateItem | null {
  const reply = /^reply on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u.exec(line);
  if (reply !== null) return { reply: reply[1] ?? "", note: reply[2] ?? "" };
  const lead =
    /^(printed|highlight|underline|icon)(?: in (red|blue|green|purple|orange))?\s+/u.exec(line);
  const shown = (lead?.[1] ?? null) as Shown;
  const ink = (lead?.[2] ?? null) as NoteInk | null;
  const rest = lead === null ? line : line.slice(lead[0].length);
  const kind = {
    ...(shown === "printed" ? { printed: true } : {}),
    ...(ink === null ? {} : { ink }),
  };
  // Only quoted words can be marked: a field, a box or a place on a page has no words to mark.
  const marks = shown === "highlight" || shown === "underline";
  const field = /^on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u.exec(rest);
  if (field !== null)
    return marks ? null : { note: field[2] ?? "", field: field[1] ?? "", ...kind };
  // A page with no words to quote, as a scan: its top, or a share of the way down.
  const spot = /^on page (\d+)(?:,? (\d{1,3})% down)?:\s*(.+)$/u.exec(rest);
  if (spot !== null && Number(spot[2] ?? "0") <= 100)
    return marks
      ? null
      : {
          note: spot[3] ?? "",
          spot: { page: spot[1] ?? "", down: Number(spot[2] ?? "0") / 100 },
          ...kind,
        };
  return quotedNote(rest, shown, kind);
}

/**
 * A note at quoted words of a page: those words highlighted, or underlined, unless the line asks for an icon or
 * printed text; `after "words"` marks the place just after them with an icon, as no word is there to mark.
 */
function quotedNote(
  rest: string,
  shown: Shown,
  kind: Pick<PdfAnnotateItem, "printed" | "ink">,
): PdfAnnotateItem | null {
  const at = /^on page (\d+) (after )?"(.+?)"(?: #(\d+))?:\s*(.+)$/u.exec(rest);
  if (at === null) return null;
  const after = at[2] !== undefined;
  if (after && (shown === "highlight" || shown === "underline")) return null;
  const mark = after || shown === "printed" || shown === "icon" ? null : (shown ?? "highlight");
  const occurrence = at[4] === undefined ? {} : { occurrence: Number(at[4]) };
  return {
    note: at[5] ?? "",
    at: { text: at[3] ?? "", page: at[1] ?? "", ...occurrence },
    ...(after ? { after: true } : {}),
    ...kind,
    ...(mark === null ? {} : { mark }),
  };
}

/** A new note's line that asks for printed text and marked words at once: the two lines that do both. */
export interface PrintedMark {
  readonly kind: "highlight" | "underline";
  /** The mark at the words, its text on the mark. */
  readonly mark: string;
  /** A printed note after the same words. */
  readonly printed: string;
  readonly text: string;
}

/** The two lines a line asking for a printed highlight or underline stands for; null for any other line. */
export function printedMarkOf(line: string): PrintedMark | null {
  const m =
    /^printed(?: in (red|blue|green|purple|orange))? (highlight|underline)(?: in (red|blue|green|purple|orange))? on page (\d+) (?:after )?"(.+?)"((?: #\d+)?):\s*(.+)$/u.exec(
      line,
    );
  if (m === null) return null;
  const [, first, mark = "", second, page = "", words = "", nth = "", text = ""] = m;
  const ink = first ?? second;
  const inked = ink === undefined ? "" : ` in ${ink}`;
  return {
    kind: mark === "underline" ? "underline" : "highlight",
    mark: `${mark}${inked} on page ${page} "${words}"${nth}: ${text}`,
    printed: `printed${inked} on page ${page} after "${words}"${nth}: ${text}`,
    text,
  };
}

/**
 * Why a printed mark's line is refused, with what to write: the mark and a printed note after the same words, or,
 * where such a note has no `room` beside them, the mark alone, with the note at `spot`, the start of a line that prints
 * it where its page has room, or a word in the reply.
 */
export function printedMarkWhy(
  m: PrintedMark,
  room: boolean,
  spot: string | null = null,
): string {
  const a = `${m.kind === "highlight" ? "a" : "an"} ${m.kind}'s text`;
  return room
    ? `${a} shows on screen only and is not printed, so write two lines: the ${m.kind}, \`${m.mark}\`, and a printed note after the same words, \`${m.printed}\``
    : `${a} opens on screen only and is not printed, and a printed note has no room beside those words: write the ${m.kind} alone, \`${m.mark}\`, and if the page is to be read on paper, ${spot === null ? "" : `print its text where the page has room, \`${spot} ${m.text}\`, or `}say in your reply that its text is not printed`;
}
