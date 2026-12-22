// A new note's line as the item a save sends. Its head says how the note shows (printed, a highlight, an underline, an
// icon), its ink, its page, and its place there: quoted words, the place after them, the line they are on, or how far
// down. They stand in any order, so a colour may follow the kind or the place, and the words notes.md lists a note
// with (`page 1, note level with "words"`, `page 1, 40% down, note in blue`), typed as a new line, make one there.
import type { PdfAnnotateItem } from "@agentic-office/contracts";
import type { NoteInk } from "@agentic-office/types";

/** What a head says, each at most once. */
interface Head {
  readonly kind?: string;
  readonly ink?: NoteInk;
  readonly page?: string;
  readonly down?: string;
  readonly words?: string;
  /** Before the quoted words: `on`, `after`, `level with`. */
  readonly how?: string;
  readonly nth?: string;
}

const KIND = "printed note|printed|highlight|underline|icon|note";
const INK = "in (?:red|blue|green|purple|orange)";
const PAGE = String.raw`(?:on )?page \d+`;
const DOWN = String.raw`\d{1,3}% down`;
/** What the words' closing quote may be followed by, to the head's colon: words may hold quotes of their own. */
const REST = String.raw`(?=(?:,? (?:${KIND}|${INK}|${PAGE}|${DOWN}))*:\s*\S)`;
const PIECE = new RegExp(
  String.raw`(?:^|,? +)(?:(?<kind>${KIND})(?=[ ,:])|in (?<ink>red|blue|green|purple|orange)(?=[ ,:])|(?:on )?page (?<page>\d+)|(?<down>\d{1,3})% down|(?:(?<how>on|after|level with) )?"(?<words>.+?)"(?: #(?<nth>\d+))?${REST})`,
  "uy",
);

/** A line's head and the text after its colon; null where a piece is none of a head's or stands twice. */
function headOf(line: string): { readonly head: Head; readonly text: string } | null {
  const head: Record<string, string> = {};
  PIECE.lastIndex = 0;
  let end = 0;
  for (let m = PIECE.exec(line); m !== null; m = PIECE.exec(line)) {
    for (const [k, v] of Object.entries(m.groups ?? {})) {
      if (v === undefined) continue;
      if (head[k] !== undefined) return null;
      head[k] = v;
    }
    end = PIECE.lastIndex;
  }
  const text = /^:\s*(.+)$/u.exec(line.slice(end))?.[1];
  return text === undefined ? null : { head: head as Head, text };
}

const REPLY = /^reply on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u;
/** On a field, a black box or a note, by its anchor. */
const ANCHORED =
  /^(?:(printed|highlight|underline|icon)(?: in (red|blue|green|purple|orange))?\s+)?on \{?([0-9a-hjkmnp-tv-z]{6})\}?:\s*(.+)$/u;

const isMark = (kind: string | undefined): kind is "highlight" | "underline" =>
  kind === "highlight" || kind === "underline";

const look = (kind: string | undefined, ink: string | undefined): Pick<PdfAnnotateItem, "printed" | "ink"> => ({
  ...(kind?.startsWith("printed") === true ? { printed: true } : {}),
  ...(ink === undefined ? {} : { ink: ink as NoteInk }),
});

/** `in yellow`, before any quoted words, of a highlight or an icon: the colour each has with no ink named. */
const OWN_YELLOW = /^(?!printed|underline)([^":]*?),? in yellow(?=[ ,:])/u;

/** A new note's line as an annotate item, or null when the line is not in any form. */
export function newNote(typed: string): PdfAnnotateItem | null {
  const line = typed.replace(OWN_YELLOW, "$1");
  const reply = REPLY.exec(line);
  if (reply !== null) return { reply: reply[1] ?? "", note: reply[2] ?? "" };
  const on = ANCHORED.exec(line);
  // Only quoted words can be marked: a field, a box or a place on a page has no words to mark.
  if (on !== null)
    return isMark(on[1]) ? null : { note: on[4] ?? "", field: on[3] ?? "", ...look(on[1], on[2]) };
  const read = headOf(line);
  if (read === null) return null;
  return read.head.words === undefined ? spotNote(read.head, read.text) : wordsNote(read.head, read.text);
}

/** A note on a page with no words to quote, as a scan: at its top, or a share of the way down. */
function spotNote({ kind, ink, page, down }: Head, note: string): PdfAnnotateItem | null {
  const share = Number(down ?? "0");
  if (page === undefined || isMark(kind) || share > 100) return null;
  return { note, spot: { page, down: share / 100 }, ...look(kind, ink) };
}

/**
 * A note at quoted words of a page: those words highlighted, or underlined, unless the line asks for an icon or
 * printed text; `after "words"` marks the place just after them with an icon, as no word is there to mark, and `level
 * with "words"` puts one near the page's edge, level with their line.
 */
function wordsNote(h: Head, note: string): PdfAnnotateItem | null {
  const [after, level] = [h.how === "after", h.how === "level with"];
  if (h.page === undefined || h.down !== undefined || ((after || level) && isMark(h.kind))) return null;
  const mark = after || level ? null : (h.kind ?? "highlight");
  // notes.md lists a long line by its first words and an ellipsis.
  const text = level ? (h.words ?? "").replace(/…$/u, "") : (h.words ?? "");
  const occurrence = h.nth === undefined ? {} : { occurrence: Number(h.nth) };
  return {
    note,
    at: { text, page: h.page, ...occurrence },
    ...(after ? { after: true } : {}),
    ...(level ? { level: true } : {}),
    ...look(h.kind, h.ink),
    ...(mark === "highlight" || mark === "underline" ? { mark } : {}),
  };
}
