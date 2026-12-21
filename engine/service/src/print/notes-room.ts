// Whether a slide's speaker notes, as LibreOffice laid their lines, fit the room under the slide, and what to do where
// they do not: a few lines too many are drawn a little smaller, not under 9 pt; more go on, on pages of their own, each
// starting at the start of a line. Pure: lines in points, no file read or written.
import type { Rect } from "@agentic-office/types";
import type { Para } from "../core/deck-write/para.ts";
import { lettersOf, type ReadLine } from "./pages-read.ts";

/** A place in the notes: before character `offset` of item `item` of paragraph `para`. */
export interface Cut {
  readonly para: number;
  readonly item: number;
  readonly offset: number;
}

export interface NotesPlan {
  /** The share of its size the text fits at; null when that is under 9 pt or the lines too many are not few. */
  readonly smaller: number | null;
  /** Where each page of its own starts. */
  readonly cuts: readonly Cut[];
}

/** The room the notes have on the slide's page and on a page of their own, in points from the page's top. */
export interface NotesRoom {
  /** The notes box as the notes page places it. */
  readonly box: Rect;
  /** The lowest a line may reach: over the page's own foot. */
  readonly foot: number;
  /** Where the text starts on a page of its own. */
  readonly top: number;
}

/** The smallest size notes are made to fit at, in points. */
const LEAST_PT = 9;
/** At most this many lines too many are made to fit by a smaller size. */
const FEW = 4;
/** A line's box reaches this far past what is drawn, in points. */
const SLACK = 1;

/** The lines in the notes box's width, from its top down. */
export function notesLines(lines: readonly ReadLine[], box: Rect): ReadLine[] {
  const own = lines.filter(
    (l) => l.rect.x1 > box.x0 && l.rect.x0 < box.x1 && l.rect.bottom > box.top,
  );
  return own.sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);
}

/** Every letter and digit of the notes in order, each with its place. */
function lettersAt(paras: readonly Para[]): { readonly letter: string; readonly at: Cut }[] {
  const out: { letter: string; at: Cut }[] = [];
  paras.forEach((p, para) =>
    p.items.forEach((x, item) => {
      if (x.kind !== "run") return;
      let offset = 0;
      for (const ch of x.text) {
        for (const letter of lettersOf(ch)) out.push({ letter, at: { para, item, offset } });
        offset += ch.length;
      }
    }),
  );
  return out;
}

/**
 * How many of the notes' letters `drawn` holds from their first on, and whether the two agree. A list's numbers are
 * drawn and are not the text's: they are passed over. A script drawn in another order than it is written does not
 * agree, and its count is that of the letters drawn.
 */
function passed(letters: readonly { readonly letter: string }[], drawn: string): { n: number; agree: boolean } {
  let n = 0;
  for (const c of drawn) if (letters[n]?.letter === c) n++;
  const agree = n >= 0.9 * drawn.length;
  return { n: agree ? n : Math.min(drawn.length, letters.length), agree };
}

/** The marks that open the word a letter starts, as in ("so"; or where the count is a guess, the whole word before it. */
const OPENING = /(?<=^|\s)[^\s\p{L}\p{N}]+$/u;
const WORD = /(?<=^|\s)\S{1,40}$/u;

/** The place the letter after the first `n` stands at, from the start of its word. */
function startOf(
  paras: readonly Para[],
  letters: ReturnType<typeof lettersAt>,
  { n, agree }: { readonly n: number; readonly agree: boolean },
): Cut | null {
  const at = letters[n]?.at;
  if (at === undefined) return null;
  const x = paras[at.para]?.items[at.item];
  const before = x?.kind === "run" ? x.text.slice(0, at.offset) : "";
  const back = (agree ? OPENING : WORD).exec(before)?.[0].length ?? 0;
  return { ...at, offset: at.offset - back };
}

const same = (a: Cut | undefined, b: Cut): boolean =>
  a?.para === b.para && a.item === b.item && a.offset === b.offset;

/** What the notes' lines need, or null when they fit the room under the slide. */
export function planOf(lines: readonly ReadLine[], paras: readonly Para[], smallest: number, room: NotesRoom): NotesPlan | null {
  const last = lines.at(-1);
  const first = lines[0];
  if (first === undefined || last === undefined || last.rect.bottom <= room.foot + SLACK) return null;
  const over = lines.filter((l) => l.rect.bottom > room.foot + SLACK).length;
  const share = (0.98 * (room.foot - room.box.top)) / (last.rect.bottom - room.box.top);
  const smaller = over <= FEW && smallest * share >= LEAST_PT ? share : null;
  const letters = lettersAt(paras);
  const cuts: Cut[] = [];
  let drawn = "";
  /** The page being filled: the top of its first line, and how far down from it a line may end. */
  let top = first.rect.top;
  let height = room.foot - first.rect.top;
  for (const l of lines) {
    if (l.rect.bottom - top > height + SLACK && l !== first) {
      const cut = startOf(paras, letters, passed(letters, drawn));
      if (cut !== null && !same(cuts.at(-1), cut)) cuts.push(cut);
      top = l.rect.top;
      height = room.foot - room.top;
    }
    drawn += l.letters;
  }
  return { smaller, cuts };
}
