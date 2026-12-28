// notes.md's lines: the file's notes and marks, one a line, after the forms that add one. A note of the agent's own, a
// sticky note, a printed note or marked words under its author's name, is changed by its text and removed with its
// line; another's is read only. A new line is a new note: at quoted words of a page, those words highlighted, or
// underlined, with its text on the mark; on a field, a box or a place on a page, or starting `icon`, an icon; starting
// `printed`, text on the page, in blue. An ink after the first word, `highlight in green`, colours any of them by what
// its note finds; a note of ours shows its ink after its kind, where a line changes it. `reply on` answers a note in
// its thread. A `stamp` line, after the notes, is text printed on pages as part of them (stamps.ts).
import type { NoteLine, PdfProjection } from "@agentic-office/contracts";
import {
  advice,
  both,
  fact,
  guideText,
  type GuideForm,
  type GuideLine,
} from "@agentic-office/contracts/folder";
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

/** Where a note stands, as its line says it after its kind: ` on "two days"`, ` replying to {anchor}`. */
export function noteWhere(n: NoteLine, all: readonly NoteLine[]): string {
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
  const prefix = `${head}${inked ? inkWords(n.ink) : ""}${noteWhere(n, all)}${by}${date}${mine ? "" : " (read only)"}:`;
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

export const NOTE_FORMS: readonly GuideLine[] = [
  fact("# Add a note: `on {anchor}: text` puts an icon on that field, black box or note;"),
  // A note about particular words marks them, so a reader on screen sees which; an icon alone is for an area.
  fact(
    '# `on page 3 "words": text` highlights those words of pages/03.md, its text on the mark; `underline on ...`',
  ),
  fact(
    '# underlines them; for an area, `icon on ...` puts an icon by them, `on page 3 level with "words"` one in the margin.',
  ),
  fact(
    '# `on page 3 after "words": text` marks the place after them, where words went out or go in;',
  ),
  fact(
    "# `on page 3: text` at the top of a page with no words, `icon in blue on page 3, 40% down: text` lower.",
  ),
  // A pop-up prints nowhere, so what a reader of the paper must see is printed; and one who finds some of a review's
  // notes on the paper takes them for all of it. A note copied into a calendar or a list is read without its page, so it
  // carries what each entry needs.
  both(
    fact("# "),
    advice("Print all of a review's notes or none: on a form or contract, "),
    fact("`printed ` before a note prints it"),
  ),
  both(
    fact("# beside what it marks"),
    advice(", for pages read on paper"),
    fact(", its text never cut to fit. A highlight's or icon's text pops up"),
  ),
  both(
    fact("# on screen only."),
    advice(
      " A note's dates or actions to copy each carry their amount and condition; leave out what does not apply.",
    ),
  ),
  // General advice: a reader finds a finding's notes, or their own, by their colour; red reads as a warning.
  fact(
    "# An ink after the first word (`highlight in green `; red, blue, purple, orange) says what",
  ),
  both(
    fact("# it finds or whom it is for"),
    advice("; red warns"),
    fact("; printed's own is blue."),
    advice(" A note about a figure marks that figure,"),
  ),
  advice("# not its row's label; one about a sum or a group marks each part, a line each."),
  // General advice: a note read in a list of comments, away from its page, still says what to change.
  advice(
    "# A note asking for a change stands alone: names the section, quotes the words, gives the new text.",
  ),
  // The words the user gave are the note; what ao adds only frames them.
  advice(
    "# Words the request gives for a note go in it whole; yours may come before them, never in their place.",
  ),
  both(
    fact("# Change a note of yours by its text, its ink after its kind"),
    advice(" as its finding changes"),
    fact("; delete its line to"),
  ),
  fact(
    "# remove it. (read only) marks another's, which `remove {anchor}` or `remove notes by \"Name\"` removes;",
  ),
  fact("# `reply on {anchor}: text` answers one."),
  fact('# A save\'s `--author "<name>"` signs new notes as the person you work for.'),
  fact(
    "# `stamp on pages 7-10, bottom left: TEXT` prints TEXT as part of those pages, at a corner, an edge's middle or the",
  ),
  fact(
    "# centre; `, N pt` sets its size, `, numbered` counts up the number TEXT ends with. Edit or delete its line to",
  ),
  fact("# change or remove it. New words on one page are a new line of its pages/NN.md, like the line before it, or"),
  fact("# as `{N% down, N% across, N pt, red} text` says."),
];

/**
 * notes.md whole, its note entries in line order and its stamps after them; a note written in a printed place is that
 * place's value in fields.md.
 */
export function notesFile(
  name: string,
  x: PdfProjection,
  form?: GuideForm,
): { text: string; entries: NoteEntry[]; stamps: StampEntry[] } {
  const places = new Set(x.pages.flatMap((p) => (p.places ?? []).map((q) => q.anchor)));
  const entries = x.notes
    .filter((n) => n.field === null || !places.has(n.field.anchor))
    .map((n) => noteEntry(n, x.notes));
  const stamps = stampEntries(x);
  const none = entries.length + stamps.length === 0;
  const head = `# The notes and marks of ${name}, one a line${none ? ": none yet" : ""}.`;
  const lines = [head, ...guideText(NOTE_FORMS, form), ...entries.map(noteLine), ...stamps.map((s) => s.line)];
  return { text: `${lines.join("\n")}\n`, entries, stamps };
}

/** A new note's line that asks for printed text and marked words at once: the two lines that do both. */
export interface PrintedMark {
  readonly kind: "highlight" | "underline";
  /** The mark at the words, its text on the mark. */
  readonly mark: string;
  /** A printed note after the same words. */
  readonly printed: string;
  readonly text: string;
  /** The two lines with their words left open. */
  readonly open: { readonly mark: string; readonly printed: string };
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
  const linesFor = (at: string): { mark: string; printed: string } => ({
    mark: `${mark}${inked} on page ${page} ${at}: ${text}`,
    printed: `printed${inked} on page ${page} after ${at}: ${text}`,
  });
  const kind = mark === "underline" ? "underline" : "highlight";
  return { kind, text, ...linesFor(`"${words}"${nth}`), open: linesFor('"..."') };
}

/** What a refused printed mark's line is told to write, as a save has tried it (cli's pdf/printed-marks.ts). */
export type MarkAdvice =
  /** The mark and a printed note after the same words. */
  | { readonly how: "both" }
  /** The mark alone, no printed note having room beside the words; `spot` starts a line that prints it on its page. */
  | { readonly how: "alone"; readonly spot: string | null }
  /** The words named are not where the line says, for `reason`, so no line of them can be written yet. */
  | { readonly how: "reworded"; readonly reason: string };

/** Why a printed mark's line is refused, with what to write; the words it names wrong come first. */
export function printedMarkWhy(m: PrintedMark, advice: MarkAdvice): string {
  const a = `${m.kind === "highlight" ? "a" : "an"} ${m.kind}'s text`;
  switch (advice.how) {
    case "both":
      return `${a} shows on screen only and is not printed, so write two lines: the ${m.kind}, \`${m.mark}\`, and a printed note after the same words, \`${m.printed}\``;
    case "alone":
      return `${a} opens on screen only and is not printed, and a printed note has no room beside those words: write the ${m.kind} alone, \`${m.mark}\`, and if the page is to be read on paper, ${advice.spot === null ? "" : `print its text where the page has room, \`${advice.spot} ${m.text}\`, or `}say in your reply that its text is not printed`;
    case "reworded":
      return `${advice.reason}; ${a} shows on screen only and is not printed, so once the words are right write two lines: the ${m.kind}, \`${m.open.mark}\`, and a printed note after the same words, \`${m.open.printed}\``;
  }
}
