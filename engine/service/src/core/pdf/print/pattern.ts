// How a new line is set that goes among rows of its kind: a contents entry with its number at their right side and dots
// as theirs, a table's row with each cell in its column and on the column's side, a list's point after their mark.
import type { ObjectDoc } from "../objects/index.ts";
import type { Page } from "../words/page.ts";
import type { Side } from "../words/side.ts";
import type { SetRun } from "./choose.ts";
import { entryOfLine, NUMBERED, type NewLine } from "./lines.ts";
import { lookOfLetters, type Look } from "./look.ts";
import { drawnMark, lettersOf, MARK, sizeOf, type Among, type Drawn, type RowAt } from "./rows.ts";

/** One letter as the page draws it: its font, its code there, its size and colour. */
export interface Glyph {
  readonly run: SetRun;
  readonly look: Look;
}
/** A letter of the row a new one is like, by its place among the page's: the new row's letters stand in the page for those beside it. */
interface Stands {
  readonly of: number;
}
export interface EntryLike extends Stands {
  readonly kind: "entry";
  /** Where its title starts, after the number of a part where it has one, `mark`. */
  readonly x: number;
  readonly mark: ({ readonly x: number } & Stands) | null;
  readonly look: Look;
  readonly number: { readonly right: number; readonly look: Look } & Stands;
  /** Its dots: one, where the last stands, how far apart they are, and how far the first is from the title and the last from the number. */
  readonly dots: ({ readonly glyph: Glyph; readonly last: number; readonly step: number; readonly gap: number; readonly over: number } & Stands) | null;
}
export interface Column extends Stands {
  /** Which cell of the row, as the page's file parts them, holds it. */
  readonly cell: number;
  readonly side: Exclude<Side, "both">;
  readonly x: number;
  /** Where its words may stand. */
  readonly from: number;
  readonly to: number;
  readonly look: Look;
  readonly text: string;
}
export interface RowLike {
  readonly kind: "row";
  readonly columns: readonly Column[];
}
export interface PointLike extends Stands {
  readonly kind: "point";
  readonly x: number;
  readonly look: Look;
  /**
   * The mark before the words: where it stands, and it as the page draws it, or the words' own look for a number; null
   * for one that is no letter, which goes with the row's rules and boxes.
   */
  readonly mark: ({ readonly x: number; readonly glyphs: readonly Glyph[] | null; readonly look: Look; readonly text: string } & Stands) | null;
}
export interface Like {
  readonly how: EntryLike | RowLike | PointLike;
  readonly row: RowAt;
  /** The new line goes under that row, else over it. */
  readonly under: boolean;
  /** That row's title and page number, where it is an entry of a contents list. */
  readonly entry: { readonly title: string; readonly number: string } | null;
  /** Whether a row is of the kind. */
  readonly same: (r: RowAt) => boolean;
}

const LEADER = /[.…·_‥]/u;
const FIGURE = /[0-9ivxlc]/iu;
const PART = /^[(]?[\dA-Z]{1,3}(?:\.\d+)*[.)]?$/u;
const isFigure = (s: string): boolean => /\d/u.test(s) && !/\p{L}{2}/u.test(s);

const wordsOf = (letters: readonly Drawn[], gap: number): Drawn[][] => {
  const out: Drawn[][] = [];
  for (const l of letters) {
    const last = out.at(-1);
    if (last !== undefined && l.x0 - (last.at(-1)?.x1 ?? 0) <= gap) last.push(l);
    else out.push([l]);
  }
  return out;
};
const textOf = (letters: readonly Drawn[]): string => letters.map((l) => l.ch).join("");

/** Reads the rows of one page as what a new line may be like. */
export class Patterns {
  private readonly doc: ObjectDoc;
  private readonly p: Page;
  /** The text's sides. */
  private readonly area: { readonly x0: number; readonly x1: number };
  constructor(doc: ObjectDoc, p: Page, area: { readonly x0: number; readonly x1: number }) {
    [this.doc, this.p, this.area] = [doc, p, area];
  }

  private look(k: number, letters: readonly Drawn[]): Look | null {
    return lookOfLetters(this.doc, this.p, k, letters.map((l) => l.i));
  }
  private glyph(k: number, l: Drawn): Glyph | null {
    const [g, look] = [this.p.glyphs[l.i]?.[0], this.look(k, [l])];
    const [font, code] = [g?.show.state.font, g?.show.glyphs[g.k]?.code];
    return font == null || code === undefined || look === null ? null : { run: { font, letters: [{ ch: l.ch, code, w: font.width(code) / 1000 }] }, look };
  }

  /** A row as an entry; null for one that has no number set apart at its end. */
  private entry(r: RowAt): EntryLike | null {
    const lines = r.cells.flat();
    const [first, k] = [lines[0] ?? -1, lines.at(-1) ?? -1];
    const [head, all] = [lettersOf(this.p, first), lettersOf(this.p, k)];
    if (head === null || all === null) return null;
    const size = sizeOf(this.p.page.lines[k]);
    const word = wordsOf(all, 0.15 * size).at(-1) ?? [];
    const number = word.slice(word.findLastIndex((l) => LEADER.test(l.ch)) + 1);
    const before = all.slice(0, all.length - number.length);
    const leader = before.slice(before.findLastIndex((l) => !LEADER.test(l.ch)) + 1);
    const title = all.slice(0, before.length - leader.length);
    const [n0, t0] = [number[0], head[0]];
    if (n0 === undefined || t0 === undefined || number.length > 6 || !number.every((l) => FIGURE.test(l.ch))) return null;
    const apart = n0.x0 - (title.at(-1)?.x1 ?? n0.x0);
    // A table's row with no dots is set by its columns.
    if (leader.length < 3 && (r.table || apart < 1.5 * size || title.length === 0)) return null;
    const [look, own] = [this.look(first, first === k && title.length > 0 ? title : head), this.look(k, number)];
    if (look === null || own === null) return null;
    const [part, then] = wordsOf(first === k ? title : head, 0.5 * size);
    const marked = part !== undefined && then?.[0] !== undefined && PART.test(textOf(part));
    return { kind: "entry", x: marked ? (then[0]?.x0 ?? t0.x0) : t0.x0, mark: marked ? { x: t0.x0, of: t0.i } : null, look, of: (marked ? then[0] : t0)?.i ?? t0.i, number: { right: number.at(-1)?.x1 ?? 0, look: own, of: n0.i }, dots: this.dotsOf(k, leader, title.at(-1)?.x1 ?? 0, n0.x0) };
  }
  private dotsOf(k: number, leader: readonly Drawn[], title: number, number: number): EntryLike["dots"] {
    const last = leader.at(-1);
    const glyph = last === undefined ? null : this.glyph(k, last);
    if (leader.length < 3 || last === undefined || glyph === null) return null;
    const steps = leader.slice(1).map((l, n) => l.x0 - (leader[n]?.x0 ?? 0)).sort((a, b) => a - b);
    return { glyph, last: last.x0, step: steps[Math.floor(steps.length / 2)] ?? 0, gap: (leader[0]?.x0 ?? 0) - title, over: number - last.x1, of: last.i };
  }

  /** A row's words by its columns, as the gaps between them show. */
  private parts(r: RowAt): { readonly cell: number; readonly k: number; readonly letters: Drawn[] }[] | null {
    const cells = r.cells.map((c, cell) => {
      const k = c[0] ?? -1;
      const letters = lettersOf(this.p, k);
      return letters === null ? null : wordsOf(letters, 0.7 * sizeOf(this.p.page.lines[k])).map((w) => ({ cell, k, letters: w }));
    });
    return cells.includes(null) ? null : cells.flatMap((c) => c ?? []);
  }

  /** The columns of a table for a row of `count` cells, as its row `r` and those over and under it set them. */
  private columns(r: RowAt, cells: readonly string[], rows: readonly RowAt[]): RowLike | null {
    const all = this.parts(r);
    if (all === null || (cells.length !== all.length && cells.length !== r.cells.length)) return null;
    const others = rows.flatMap((x) => {
      const parts = this.parts(x) ?? [];
      return parts.length === all.length ? [parts.map((c) => ({ x0: c.letters[0]?.x0 ?? 0, x1: c.letters.at(-1)?.x1 ?? 0 }))] : [];
    });
    const columns = all.flatMap(({ cell, k, letters }, n): Column[] => {
      const look = this.look(k, letters);
      const at = others.flatMap((o) => o[n] ?? []);
      const spread = (of: (c: { x0: number; x1: number }) => number): number => Math.max(...at.map(of)) - Math.min(...at.map(of));
      const by = { left: spread((c) => c.x0), centre: spread((c) => (c.x0 + c.x1) / 2), right: spread((c) => c.x1) };
      const least = Math.min(by.left, by.centre, by.right) + 0.7;
      const order = isFigure(textOf(letters)) ? (["right", "left", "centre"] as const) : (["left", "right", "centre"] as const);
      const side = order.find((s) => by[s] <= least) ?? "left";
      const [x0, x1] = [letters[0]?.x0 ?? 0, letters.at(-1)?.x1 ?? 0];
      const [before, after] = [others.flatMap((o) => o[n - 1]?.x1 ?? []), others.flatMap((o) => o[n + 1]?.x0 ?? [])];
      const apart = 0.4 * (look?.size ?? 1);
      const from = before.length === 0 ? Math.min(this.area.x0, x0) : Math.max(...before) + apart;
      const to = after.length === 0 ? Math.max(this.area.x1, x1) : Math.min(...after) - apart;
      return look === null ? [] : [{ cell, side, x: side === "left" ? x0 : side === "right" ? x1 : (x0 + x1) / 2, from, to, look, text: textOf(letters), of: letters[0]?.i ?? -1 }];
    });
    return columns.length === all.length ? { kind: "row", columns } : null;
  }

  private point(r: RowAt): PointLike | null {
    // The mark may stand in a line of its own, beside its words.
    const [a, b] = r.cells.flat();
    const said = [a, b].map((x) => this.p.page.lines[x ?? -1]?.text.trim() ?? "");
    const k = MARK.exec(`${said[0] ?? ""} x`)?.[1] === said[0] ? b : a;
    const letters = lettersOf(this.p, a);
    if (r.table || a === undefined || k === undefined || letters === null) return null;
    if (drawnMark(this.p, a) !== null) {
      const [of, look] = [letters[0], this.look(a, letters)];
      return of === undefined || look === null ? null : { kind: "point", x: of.x0, look, of: of.i, mark: null };
    }
    const mark = MARK.exec(k === a ? (said[0] ?? "") : said.join(" "))?.[1];
    const [on, rest] = [letters.slice(0, mark?.length ?? 0), k === a ? letters.slice(mark?.length ?? 0) : (lettersOf(this.p, k) ?? [])];
    const [look, own] = [this.look(k, rest), this.look(a, on)];
    if (mark === undefined || textOf(on) !== mark || rest[0] === undefined || look === null || own === null) return null;
    const glyphs = on.flatMap((l) => this.glyph(a, l) ?? []);
    return { kind: "point", x: rest[0].x0, look, of: rest[0].i, mark: { of: on[0]?.i ?? -1, x: on[0]?.x0 ?? 0, glyphs: glyphs.length === on.length && !/[\p{L}\p{N}]/u.test(mark) ? glyphs : null, look: own, text: mark } };
  }

  /** The cells of an entry typed with no sign between, `Its title 5`, among rows of a title and a number. */
  private cellsOf(l: NewLine, tables: readonly RowAt[]): readonly string[] | null {
    const now = entryOfLine(l);
    const two = tables.some((r) => r.cells.length === 2 && FIGURE.test(this.p.page.lines[r.cells[1]?.[0] ?? -1]?.text ?? ""));
    return now !== null && (l.number !== null || two) ? [now.title, now.number] : null;
  }

  /** The rows a line goes among as those it is like; null where they are none, or it says a look or a place of its own. */
  like(l: NewLine, among: Among): Like | null {
    const as = this.near(l, among);
    if (as === null) return null;
    const text = as.row.cells.flat().map((k) => this.p.page.lines[k]?.text.trim() ?? "").join(" ");
    const [, title, number] = NUMBERED.exec(text) ?? [];
    const entry = as.how.kind === "point" || title === undefined || number === undefined ? null : { title: title.replace(/[\s.…·_‥]+$/u, ""), number };
    return { ...as, under: as.row === among.over, entry };
  }

  private near(l: NewLine, { over, next, rows }: Among): Omit<Like, "under" | "entry"> | null {
    // A row put into a line of several is of their kind, though the reader took them for a heading.
    if ((l.heading > 0 && l.row === null) || Object.values(l.said).some((v) => v !== null)) return null;
    const near = [over, next].flatMap((r) => r ?? []);
    const entries = entryOfLine(l) === null ? [] : near.flatMap((row) => {
      const how = this.entry(row);
      return how === null ? [] : [{ row, how }];
    });
    const [a, b] = entries;
    const best = a !== undefined && b !== undefined && (b.how.mark?.x ?? b.how.x) < (a.how.mark?.x ?? a.how.x) - 2 ? b : a;
    if (best !== undefined) return { ...best, same: (r) => this.entry(r) !== null };
    const tables = near.filter((r) => r.table);
    const cells = l.cells ?? this.cellsOf(l, tables);
    if (cells !== null && tables.length > 0) {
      // A table's first row may be its heading's, which its others look unlike.
      const heads = tables.length === 2 && tableOf(rows, tables[0] as RowAt)[0] === over;
      for (const row of heads ? tables.toReversed() : tables) {
        const how = this.columns(row, cells, tableOf(rows, row));
        if (how !== null) return { how, row, same: (r) => r.table };
      }
      return null;
    }
    const points = near.flatMap((row) => {
      const how = this.point(row);
      return how === null ? [] : [{ row, how }];
    });
    const [p] = points;
    // A point typed with no mark has that of those round it, but no number, and after a list's last it is one where the
    // page's file shows no marks.
    const { mark } = p?.how ?? {};
    const asThey = mark === null ? p?.row === over || points.length === 2 : mark?.glyphs != null && points.length === 2;
    return p !== undefined && (asThey || MARK.test(l.text)) ? { ...p, same: (r) => this.point(r) !== null } : null;
  }
}

/** The rows of the table that holds `row`: those next to it, one after another. */
export function tableOf(rows: readonly RowAt[], row: RowAt): RowAt[] {
  const k = rows.indexOf(row);
  let [from, to] = [k, k];
  while (rows[from - 1]?.table === true) from--;
  while (rows[to + 1]?.table === true) to++;
  return rows.slice(from, to + 1);
}
