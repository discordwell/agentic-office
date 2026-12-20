// The lines of one printed label, for place.ts: a label that wraps onto a widget's band back to its item's first
// line, a label's lines above its nearest, a button's words that run on below it, an item number set in its own
// column, and a margin's column of notes, which is no label for a box beside it. Items and line numbers are read by
// the patterns here.
import type { Piece } from "./page-text.ts";

/** A wrapped label's lines start within this many points of each other. */
export const SAME_EDGE = 4;
/** An item number hangs left of its text by at most this many ems. */
export const HANG_EM = 3;
export const WRAP_LINES = 6;
/** A wrapped label's lines are set this close, in ems; an item's first line over its hanging text a little apart. */
export const WRAP_GAP_EM = 0.6;
export const HANG_WRAP_EM = 0.8;
/** A column of three short lines or more, set this close in turn, in ems, is a margin's notes. */
export const MARGIN_WORDS = 5;
export const MARGIN_GAP_EM = 0.5;

export const ITEM: RegExp =
  /^(?:\(?[0-9]{1,2}[a-z]?[.)]?|\(?[a-z]\)|\([ivx]+\)|[a-z](?=\s\p{Lu})|[A-Z]\.?|Step \d)\s/u;
export const ITEM_ONLY: RegExp =
  /^(?:\(?[0-9]{1,2}[a-z]?[.)]?|\(?[a-z]\)|[A-Z]|\(?[ivx]{2,4}[.)]?)$/u;
/** A line number as IRS forms set it beside a box: "13", "1h", "16c". */
export const LINE_NO: RegExp = /^\d{1,2}[a-z]?$/u;
/** The words of one option of a question, which name nothing without it. */
export const OPTION: RegExp = /^(?:yes|no|other|date|you|spouse)[.:]?$/iu;
export const YES_NO: RegExp = /^(?:yes|no)\.?$/iu;
/** One option word, or one word of under four letters ("Ext.", "No."): it needs its question to name a field. */
export const bareOption = (text: string): boolean => {
  const t = text.trim();
  return !/\s/u.test(t) && (OPTION.test(t) || (t.match(/\p{L}/gu)?.length ?? 0) < 4);
};

/** The page's pieces as the line rules read them. */
export interface PieceSet {
  readonly pieces: readonly Piece[];
  /** Pieces a widget reads as its own words. */
  readonly taken: ReadonlySet<Piece>;
  /** No widget stands on the piece's band. */
  free(p: Piece): boolean;
  /** Every widget on the piece's band has words after it there: blanks inside a sentence, not a line's own box. */
  inline(p: Piece): boolean;
}

export const join = (pieces: readonly Piece[]): string => pieces.map((p) => p.text).join(" ");
export const letters = (text: string): number => text.match(/\p{L}/gu)?.length ?? 0;

/** A line number set by its box goes before its line's words, as a person reads the line: "13 FUTA tax deposited". */
export function numberFirst(pieces: readonly Piece[]): Piece[] {
  const head = pieces[0];
  const last = pieces.at(-1);
  if (pieces.length < 2 || head === undefined || last === undefined || !LINE_NO.test(last.text))
    return [...pieces];
  // A line that opens with its own number keeps it there.
  if (/^\(?\d/u.test(head.text)) return [...pieces];
  return [last, ...pieces.slice(0, -1)];
}

/** The same piece, though firstSentence cut a copy of it. */
export const same = (p: Piece, q: Piece): boolean => p.line === q.line && p.rect.x0 === q.rect.x0;

/** The first sentence of a run, when the run goes on to text that belongs to the next widget. */
export function firstSentence(run: readonly Piece[]): Piece[] {
  const text = join(run);
  const m = /^(.+?[.?!])\s+\S/u.exec(text);
  const head = run[0];
  if (m?.[1] === undefined || head === undefined) return [...run];
  const x1 = head.rect.x0 + (m[1].length / text.length) * (head.rect.x1 - head.rect.x0);
  return [{ ...head, text: m[1], rect: { ...head.rect, x1 }, reach: x1 }];
}

/** The short lines at a piece's left edge set close in turn, top to bottom, up to two each way. */
function column(set: PieceSet, p: Piece): Piece[] {
  const short = (q: Piece): boolean =>
    q.text.split(" ").length <= MARGIN_WORDS && !ITEM.test(q.text);
  if (!short(p)) return [p];
  const out = [p];
  for (const down of [false, true]) {
    let at = p;
    for (let k = 0; k < 2; k++) {
      const a = at;
      const next = set.pieces.find((q) => {
        const gap = down ? q.rect.top - a.rect.bottom : a.rect.top - q.rect.bottom;
        return (
          q !== a &&
          short(q) &&
          Math.abs(q.rect.x0 - a.rect.x0) <= SAME_EDGE &&
          gap >= -1 &&
          gap <= MARGIN_GAP_EM * a.size
        );
      });
      if (next === undefined) break;
      if (down) out.push(next);
      else out.unshift(next);
      at = next;
    }
  }
  return out;
}

/**
 * A piece in a column of three short lines or more at one left edge, set close in turn: a margin's notes. Lines that
 * open with an item ("b Social security wages") are a list of lines, not notes.
 */
export const marginal = (set: PieceSet, p: Piece): boolean => column(set, p).length >= 3;

/**
 * A margin's notes that run on as one sentence, a later line opening in lower case ("If more / than four /
 * dependents,"): the label of the box they end at, never of a box beside them however near.
 */
export function notes(set: PieceSet, p: Piece): boolean {
  const col = column(set, p);
  return col.length >= 3 && col.slice(1).some((q) => /^\p{Ll}/u.test(q.text));
}

/**
 * The earlier lines of a label that wraps onto a band: above it at its left edge, back to its item's first line,
 * whose item may hang left of the text column ("c Qualified..." over "married filing jointly), enter..."), with the
 * item number set in its own column before the first line. A line with a blank inside its sentence is still the
 * label's. `hang`: false for a button, whose words before it are the end of its item's text ("Check if a list of
 * designees is attached"), not the item's name. With no item at the top, the lines above the last that ends a sentence
 * are a paragraph of their own.
 */
export function wrapAbove(set: PieceSet, from: Piece, hang: boolean): Piece[] {
  const out: Piece[] = [];
  let at = from;
  // A margin's notes run on beside a table's rows, whose boxes stand on their bands.
  const flows = notes(set, from);
  for (let k = 0; k < WRAP_LINES; k++) {
    const a = at;
    const close = (p: Piece, em: number): boolean =>
      p.rect.bottom <= a.rect.top + 1 &&
      a.rect.top - p.rect.bottom <= em * a.size &&
      Math.abs(p.size - a.size) <= 0.6 &&
      (flows || set.free(p) || set.inline(p));
    const edge = (p: Piece): boolean =>
      Math.abs(p.rect.x0 - a.rect.x0) <= SAME_EDGE && close(p, WRAP_GAP_EM);
    const itemLine = (p: Piece): boolean =>
      ITEM.test(p.text) &&
      p.rect.x0 < a.rect.x0 &&
      a.rect.x0 - p.rect.x0 <= HANG_EM * a.size &&
      close(p, HANG_WRAP_EM);
    const up = set.pieces.find(edge) ?? (hang ? set.pieces.find(itemLine) : undefined);
    if (up === undefined) break;
    out.unshift(up);
    if (ITEM.test(up.text)) break;
    at = up;
  }
  const top = out[0] ?? from;
  const item = !hang || ITEM.test(top.text) ? null : itemBefore(set, top);
  if (item !== null || ITEM.test(top.text)) return item === null ? out : [item, ...out];
  // A line that ends a sentence before one that opens with a capital ends an instruction set over a labelled box.
  const lines = [...out, from];
  const ends = lines.findLastIndex(
    (p, i) => /[.!?]$/u.test(p.text) && /^\p{Lu}/u.test(lines[i + 1]?.text ?? ""),
  );
  return out.slice(ends + 1);
}

/** An item number set on a piece's line just before it, in its own column. */
export function itemBefore(set: PieceSet, p: Piece): Piece | null {
  return (
    set.pieces.find(
      (q) =>
        // On the piece's band: a form sets an item number as a text line of its own.
        Math.min(q.rect.bottom, p.rect.bottom) - Math.max(q.rect.top, p.rect.top) >=
          0.5 * Math.min(q.rect.bottom - q.rect.top, p.rect.bottom - p.rect.top) &&
        ITEM_ONLY.test(q.text) &&
        q.rect.x1 <= p.rect.x0 &&
        p.rect.x0 - q.rect.x1 <= HANG_EM * p.size,
    ) ?? null
  );
}

/** The lines a button's words run on to: set below at the same left edge, with no widget on their band. */
export function runOn(set: PieceSet, first: Piece, run: readonly Piece[]): Piece[] {
  const out: Piece[] = [];
  let last = run.at(-1) as Piece;
  for (let k = 0; k < 2; k++) {
    const next = set.pieces.find(
      (p) =>
        Math.abs(p.rect.x0 - first.rect.x0) <= 3 &&
        p.rect.top >= last.rect.bottom - 1 &&
        p.rect.top - last.rect.bottom <= 0.6 * p.size &&
        set.free(p),
    );
    if (next === undefined) break;
    out.push(next);
    last = next;
    if (/[.:?!)]$/u.test(next.text)) break;
  }
  return out;
}

/**
 * The lines a button's words run on from: set above them at their left edge, with no widget on their band, when the
 * words on the band open in lower case ("Check here if you used an" over "alternative procedure authorized").
 */
export function wrapUp(set: PieceSet, first: Piece): Piece[] {
  const out: Piece[] = [];
  let at = first;
  for (let k = 0; k < 2 && /^\p{Ll}/u.test(at.text); k++) {
    const a = at;
    const up = set.pieces.find(
      (p) =>
        Math.abs(p.rect.x0 - a.rect.x0) <= 3 &&
        p.rect.bottom <= a.rect.top + 1 &&
        a.rect.top - p.rect.bottom <= 0.6 * a.size &&
        !/[.:?!)]$/u.test(p.text) &&
        set.free(p),
    );
    if (up === undefined) break;
    out.unshift(up);
    at = up;
  }
  return out;
}

/**
 * Up to three lines of the same label above a piece: close above it, in its size, at its left edge, centred on it,
 * or starting a little left of it and running over it, as a label's first line over its indented second. A sentence
 * that ends over a line opening a new one ends the label: "named on line 5." over "Employer's or payer's name".
 */
export function upward(set: PieceSet, from: Piece): Piece[] {
  const out: Piece[] = [];
  let at = from;
  const mid = (p: Piece): number => (p.rect.x0 + p.rect.x1) / 2;
  const width = (p: Piece): number => p.rect.x1 - p.rect.x0;
  for (let k = 0; k < 3 && !ITEM.test(at.text); k++) {
    const a = at;
    const over = (p: Piece): boolean =>
      p.rect.x0 < a.rect.x0 && a.rect.x0 - p.rect.x0 <= HANG_EM * a.size && p.rect.x1 >= a.rect.x1;
    const up = set.pieces.find(
      (p) =>
        !set.taken.has(p) &&
        (Math.abs(p.rect.x0 - a.rect.x0) <= SAME_EDGE ||
          Math.abs(mid(p) - mid(a)) <= 0.25 * Math.max(width(p), width(a)) ||
          over(p)) &&
        p.rect.bottom <= a.rect.top + 1 &&
        a.rect.top - p.rect.bottom <= 0.5 * a.size &&
        Math.abs(p.size - a.size) <= 0.6 &&
        set.free(p),
    );
    if (up === undefined || (up.text.endsWith(".") && /^\p{Lu}/u.test(a.text))) break;
    out.unshift(up);
    at = up;
  }
  return out;
}
