// A printed line laid out with its changed words: the letters that stay move only as far as the words before them take
// more or less room, from the side of the line that holds (side.ts). What does not fit the line's room is drawn up to
// 5 % narrower; past that the change is refused with how many letters fit, as nothing is set on another line.
import type { DrawFont } from "../fill/fonts.ts";
import { advance } from "../content/walk.ts";
import type { Faces } from "./faces.ts";
import type { Letter, LineEdit } from "./onlines.ts";
import type { Side } from "./side.ts";

/** A new letter, its code, null for a blank the font has no code for, and where it starts along the line. */
export interface NewLetter {
  readonly code: number | null;
  readonly ch: string;
  readonly at: number;
}
/** New words of a line, drawn before its letter `before` as the letter `like` is drawn. */
export interface NewWords {
  /** The first letter they replace; `before` itself where they replace none. */
  readonly first: number;
  readonly before: number;
  readonly like: number;
  readonly font: DrawFont;
  readonly narrow: number;
  readonly letters: readonly NewLetter[];
  readonly from: number;
  readonly to: number;
}
export interface LaidLine {
  /** How far each letter of the line moves along; null for one taken out. */
  readonly moves: readonly (number | null)[];
  readonly words: readonly NewWords[];
}
export type LayRefusal =
  | { readonly why: "room"; readonly fits: number; readonly has: number; readonly text: string }
  | { readonly why: "letters"; readonly missing: readonly string[]; readonly text: string };

/** New letters in one font, a blank it has no code for as null. */
export interface Piece {
  readonly font: DrawFont;
  readonly letters: readonly { readonly ch: string; readonly code: number | null }[];
}
/** Sets words in another font than `own`, which lacks a letter of them, as `like` is drawn; null where none will do. */
export type Stand = (text: string, own: DrawFont, like: Letter) => readonly Piece[] | null;

/** The least new words are drawn at, of their width. */
const NARROW = 0.95;

export interface LineSpace {
  /** Where each letter starts and ends along the line. */
  readonly start: readonly number[];
  readonly end: readonly number[];
  /** Along the line, one unit of text space at the letter's show operator, below 0 where it runs back. */
  readonly unit: (k: number) => number;
}

/** The middle one of some numbers, or `none` of none. */
function median(xs: readonly number[], none: number): number {
  const s = [...xs].sort((a, b) => a - b);
  return s[Math.floor(s.length / 2)] ?? none;
}

interface Drafted {
  readonly e: LineEdit;
  readonly like: number;
  /** The new letters by their fonts, each with how far it moves along, unnarrowed. */
  readonly pieces: readonly { readonly font: DrawFont; readonly letters: readonly { readonly ch: string; readonly code: number | null; readonly w: number }[] }[];
  /** Where the replaced words start and what follows them starts. */
  readonly from: number;
  readonly to: number;
}

const sum = (xs: readonly number[]): number => xs.reduce((n, x) => n + x, 0);

function draft(
  e: LineEdit,
  letters: readonly Letter[],
  at: LineSpace,
  o: { readonly faces: Faces; readonly stand: Stand },
  blank: number,
): Drafted | LayRefusal | null {
  // Put in after a letter, unless a blank after them parts them from the word they stand before.
  const like = e.a < e.b || e.shuts || e.leads === true || e.a === 0 ? e.a : e.a - 1;
  const drawn = letters[like];
  const show = drawn?.glyphs[0]?.show;
  const font = show?.state.font;
  if (drawn === undefined || show === undefined || font == null) return null;
  const { codes, missing } = o.faces.codes(font, e.text);
  const set = missing.length > 0 ? o.stand(e.text, font, drawn) : [{ font, letters: [...e.text].map((ch, i) => ({ ch, code: codes[i] ?? null })) }];
  if (set === null) return { why: "letters", missing, text: e.text };
  const unit = Math.abs(at.unit(like));
  const pieces = set.map((p) => ({
    font: p.font,
    letters: p.letters.map((l) => ({
      ...l,
      w: l.code === null || l.ch.trim() === "" ? blank : Math.abs(advance(show.state, p.font, l.code)) * unit,
    })),
  }));
  const [first, last] = [at.start[e.a] ?? 0, at.end[e.b - 1] ?? 0];
  const inside = (k: number): boolean => letters[k]?.starts === false;
  const from = e.opens || (e.a === e.b && !e.shuts && e.leads !== true && !inside(e.a)) ? (at.end[e.a - 1] ?? first) : first;
  const to = e.shuts || inside(e.b) ? (at.start[e.b] ?? last) : e.a === e.b ? from : last;
  return { e, like, pieces, from, to };
}

/** Blanks the new words stand by that they bring with them: put in after a word, or before one. */
const lead = (d: Drafted, blank: number): number => (d.e.opens && d.e.text !== "" ? blank : 0);
const trail = (d: Drafted, blank: number): number => (d.e.shuts && d.e.text !== "" ? blank : 0);

/** The line laid out: `room` is where it may start and end, `side` what holds; null where no glyph draws a letter. */
export function layLine(
  letters: readonly Letter[],
  edits: readonly LineEdit[],
  at: LineSpace,
  o: {
    readonly faces: Faces;
    readonly stand: Stand;
    readonly side: Side;
    readonly room: { readonly from: number; readonly to: number };
  },
): LaidLine | LayRefusal | null {
  const em = median(letters.map((l) => l.c.size), 10);
  const gaps = letters.flatMap((l, k) =>
    l.starts && k > 0 ? [(at.start[k] ?? 0) - (at.end[k - 1] ?? 0)] : [],
  );
  const blank = median(gaps, 0.25 * em);
  const drafts: Drafted[] = [];
  for (const e of [...edits].sort((x, y) => x.a - y.a)) {
    const d = draft(e, letters, at, o, blank);
    if (d === null || "why" in d) return d;
    drafts.push(d);
  }
  const wide = (d: Drafted): number => sum(d.pieces.flatMap((p) => p.letters.map((l) => l.w)));
  const grows = (narrow: number): number =>
    sum(drafts.map((d) => wide(d) * narrow + lead(d, blank) + trail(d, blank) - (d.to - d.from)));
  const old = { from: at.start[0] ?? 0, to: at.end.at(-1) ?? 0 };
  const [left, right] = [old.from - o.room.from, o.room.to - old.to];
  const free = {
    left: right,
    right: left,
    centre: 2 * Math.min(left, right),
    // Each blank of a justified line gives a quarter of itself.
    both: gaps.length * 0.25 * blank,
  }[o.side];
  const over = grows(1) - Math.max(0, free);
  const total = sum(drafts.map(wide));
  const narrow = over <= 0.05 * em ? 1 : 1 - over / Math.max(total, 1);
  if (narrow < NARROW) {
    // The longest of the new words is the one to shorten.
    const [text, width] = drafts
      .map((d) => [d.e.text, wide(d)] as const)
      .reduce((a, b) => (b[1] > a[1] ? b : a), ["", 0] as const);
    const has = [...text].length;
    const fits = Math.max(0, Math.floor((has * (width - over)) / Math.max(1, width)));
    return { why: "room", fits, has, text };
  }
  return placed(letters, drafts, { grown: grows(narrow), narrow, blank, side: o.side });
}

function placed(
  letters: readonly Letter[],
  drafts: readonly Drafted[],
  o: { readonly grown: number; readonly narrow: number; readonly blank: number; readonly side: Side },
): LaidLine {
  const moves: (number | null)[] = letters.map(() => 0);
  const words: NewWords[] = [];
  const start = o.side === "right" ? -o.grown : o.side === "centre" ? -o.grown / 2 : 0;
  // Justified: each blank after the line's first takes its share of what the words grew.
  const blanks = letters.filter((l, k) => l.starts && k > 0).length;
  const share = o.side === "both" && blanks > 0 ? o.grown / blanks : 0;
  let shift = start;
  let k = 0;
  // The blank before a word that new letters lead goes with them, and not again with the letters that were its first.
  let led = -1;
  const stay = (to: number): void => {
    for (; k < to; k++) {
      if (letters[k]?.starts === true && k > 0 && k !== led) shift -= share;
      moves[k] = shift;
    }
  };
  for (const d of drafts) {
    stay(d.e.a);
    if ((d.e.a < d.e.b || d.e.leads === true) && letters[d.e.a]?.starts === true && d.e.a > 0) shift -= share;
    if (d.e.leads === true) led = d.e.a;
    let x = d.from + shift + lead(d, o.blank);
    for (const { font, letters: set } of d.pieces) {
      const from = x;
      const news = set.map(({ ch, code, w }) => {
        const at = x;
        x += w * o.narrow;
        return { code, ch, at };
      });
      if (news.length > 0) words.push({ first: d.e.a, before: d.e.b, like: d.like, font, narrow: o.narrow, letters: news, from, to: x });
    }
    for (; k < d.e.b; k++) {
      if (k > d.e.a && letters[k]?.starts === true) shift -= share;
      moves[k] = null;
    }
    shift = x + trail(d, o.blank) - d.to;
  }
  stay(letters.length);
  return { moves, words };
}

/** Where the letters from `a` to `b` of a line start and end once it is laid out, words in place of some included. */
export function spanNow(laid: LaidLine, at: LineSpace, a: number, b: number): { readonly from: number; readonly to: number } {
  const words = laid.words.filter((w) => w.first <= b && Math.max(w.before, w.first + 1) > a);
  const kept = laid.moves.flatMap((m, k) =>
    m === null || k < a || k > b ? [] : [{ from: (at.start[k] ?? 0) + m, to: (at.end[k] ?? 0) + m }],
  );
  const all = [...words, ...kept];
  return { from: Math.min(...all.map((x) => x.from)), to: Math.max(...all.map((x) => x.to)) };
}
