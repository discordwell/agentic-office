// The letters of a new line that goes among rows of its kind, set as those are: pieces of one look each, their
// baselines counted from the line's first.
import type { Fonts, SetText } from "./choose.ts";
import { entryOfLine, type NewLine } from "./lines.ts";
import type { Look } from "./look.ts";
import type { Column, EntryLike, Like, PointLike } from "./pattern.ts";
import { placedAt, rowsOf, rowWidth, type PlacedRow } from "./place.ts";
import { MARK } from "./rows.ts";
import { regionOf, settable } from "./script.ts";

/** Rows of one line in one look; `cell`: which cell of a table's row they are, 0 for any other line. */
export interface Piece {
  readonly rows: readonly PlacedRow[];
  readonly size: number;
  readonly colour: string;
  readonly cell: number;
  /** The letter of the row it is set like that stands where it does, by its place among the page's; null for no such row. */
  readonly of: number | null;
}
export type SetPieces = { readonly pieces: readonly Piece[]; readonly look: Look; readonly instead: SetText["instead"]; readonly sets: readonly SetText[] };
export type Unset = { readonly missing: readonly string[] } | { readonly wide: number };

/** In sizes: the most asked from a title to its dots, from a dot to its number, and from a title to a number with none. */
const [TO_DOT, TO_NUMBER, APART] = [0.35, 0.1, 0.6];
/** A part's number before a title: "3", "2.1", "B." */
const PART = /^([(]?(?:\d{1,3}|[A-Z])(?:\.\d+)*[.)]?)\s+(\S.*)$/u;

/** Sets lines among rows they are like. */
export class LikeSetter {
  private readonly fonts: Fonts;
  /** What the page's lines say, and the file's language, which tell a script's region. */
  private readonly beside: string;
  private readonly lang: string | null;
  private readonly x1: number;
  private sets: SetText[] = [];
  /** The first thing found that keeps the line from being set. */
  private unset: Unset | null = null;
  constructor(fonts: Fonts, beside: string, lang: string | null, x1: number) {
    [this.fonts, this.beside, this.lang, this.x1] = [fonts, beside, lang, x1];
  }

  /** Words in rows from `x`, no wider than `room`. */
  private words(text: string, look: Look, at: { readonly x: number; readonly room: number; readonly side: Column["side"]; readonly base: number }): PlacedRow[] {
    const [words, { size }] = [settable(text), look];
    const set = this.fonts.set(words, "", look, null, regionOf(words, this.beside, this.lang));
    const rows = "missing" in set ? null : rowsOf(set.runs, size, at.room);
    if (rows === null) this.unset ??= "missing" in set ? set : { wide: size };
    if ("missing" in set || rows === null) return [];
    this.sets.push(set);
    return placedAt(rows, size, look.leading * size, { side: at.side, x: at.x, room: at.room, base: at.base });
  }

  private entry(l: NewLine, e: EntryLike): Piece[] {
    const { title: text, number } = entryOfLine(l) ?? { title: l.text, number: "" };
    const { look } = e;
    const [n] = this.words(number, e.number.look, { x: e.number.right, room: this.x1, side: "right", base: 0 });
    if (n === undefined) return [];
    const [, part, rest] = e.mark === null ? [] : (PART.exec(text) ?? []);
    const x = part === undefined ? (e.mark?.x ?? e.x) : e.x;
    const room = n.x - x - (e.dots === null ? APART * look.size : 2 * e.dots.step + (TO_DOT + TO_NUMBER) * look.size);
    const rows = this.words(rest ?? text, look, { x, room, side: "left", base: 0 });
    const last = rows.at(-1);
    const base = last?.base ?? 0;
    const piece = (some: readonly PlacedRow[], as: Look, of: number): Piece => ({ rows: some, size: as.size, colour: as.colour, cell: 0, of });
    return [
      ...(part === undefined || e.mark === null ? [] : [piece(this.words(part, look, { x: e.mark.x, room, side: "left", base: 0 }), look, e.mark.of)]),
      piece(rows, look, e.of),
      ...dotsTo(e.dots, (last?.x ?? x) + (last?.width ?? 0) + Math.min(TO_DOT * look.size, Math.max(0, e.dots?.gap ?? 0)), n.x - Math.min(TO_NUMBER * look.size, Math.max(0, e.dots?.over ?? 0) - 0.05), base),
      piece([{ ...n, base }], e.number.look, e.number.of),
    ];
  }

  private row(l: NewLine, columns: readonly Column[]): Piece[] {
    const now = entryOfLine(l);
    const cells = l.cells ?? (now === null ? [l.text] : [now.title, now.number]);
    return shared(cells, columns).flatMap((text, k) => {
      const c = columns[k];
      if (c === undefined || text === "") return [];
      const room = c.side === "left" ? c.to - c.x : c.side === "right" ? c.x - c.from : 2 * Math.min(c.x - c.from, c.to - c.x);
      return [{ rows: this.words(text, c.look, { x: c.x, room, side: c.side, base: 0 }), size: c.look.size, colour: c.look.colour, cell: k, of: c.of }];
    });
  }

  private point(l: NewLine, p: PointLike): Piece[] {
    const typed = MARK.exec(l.text);
    const text = typed === null ? l.text : l.text.slice(typed[0].length);
    const { mark, look } = p;
    const words = { rows: this.words(text, look, { x: p.x, room: this.x1 - p.x, side: "left", base: 0 }), size: look.size, colour: look.colour, cell: 0, of: p.of };
    if (mark === null) return [words];
    const [first] = mark.glyphs ?? [];
    const own = mark.glyphs === null || first === undefined ? this.words(typed?.[1] ?? mark.text, mark.look, { x: mark.x, room: this.x1, side: "left", base: 0 }) : null;
    const runs = (mark.glyphs ?? []).map((g) => g.run);
    const drawn = own ?? [{ runs, x: mark.x, base: 0, width: rowWidth(runs, first?.look.size ?? 0) }];
    const as = own === null ? (first?.look ?? mark.look) : mark.look;
    return [
      { rows: drawn, size: as.size, colour: as.colour, cell: 0, of: mark.of },
      words,
    ];
  }

  /** The line's pieces, or the letters no font at hand holds, or the size a word of it is too wide at. */
  setAs(l: NewLine, { how }: Like): SetPieces | Unset {
    [this.sets, this.unset] = [[], null];
    const pieces = how.kind === "entry" ? this.entry(l, how) : how.kind === "row" ? this.row(l, how.columns) : this.point(l, how);
    const look = how.kind === "row" ? (how.columns[0]?.look as Look) : how.look;
    return this.unset ?? { pieces: pieces.filter((p) => p.rows.length > 0), look, instead: this.sets.flatMap((s) => s.instead), sets: this.sets };
  }
}

/** The dots of an entry on the grid of the one it is like, from `from` to `to`. */
function dotsTo(dots: EntryLike["dots"], from: number, to: number, base: number): Piece[] {
  if (dots === null || dots.step <= 0) return [];
  const { glyph: { run, look }, last, step, of } = dots;
  const [dot] = run.letters;
  const w = (dot?.w ?? 0) * look.size;
  const xs: number[] = [];
  for (let x = last; x >= from; x -= step) if (x + w <= to) xs.unshift(x);
  const [x] = xs;
  if (dot === undefined || x === undefined) return [];
  const gap = step / look.size - dot.w;
  const letters = xs.flatMap((_, k) => (k === 0 || Math.abs(gap) < 0.002 ? [dot] : [{ ch: " ", code: -1, w: gap }, dot]));
  return [{ rows: [{ runs: [{ font: run.font, letters }], x, base, width: (xs.length - 1) * step + w }], size: look.size, colour: look.colour, cell: 0, of }];
}

/** The words of typed cells by the columns: one each, or a cell's last words one each in the columns it holds. */
function shared(cells: readonly string[], columns: readonly Column[]): readonly string[] {
  if (cells.length === columns.length) return cells;
  return cells.flatMap((c, k) => {
    // The reader makes one cell of columns that stand close.
    const more = columns.filter((x) => x.cell === k).length - 1;
    const words = c.trim().split(/\s+/u);
    const kept = Math.max(1, words.length - more);
    return more <= 0 ? [c] : [words.slice(0, kept).join(" "), ...Array.from({ length: more }, (_, n) => words[kept + n] ?? "")];
  });
}
