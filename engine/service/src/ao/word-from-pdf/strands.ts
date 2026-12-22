// The running heads and feet of a PDF (running.ts) as a Word header or footer can show them: a strand is the same
// words, or one form of page number that counts from one start, at one place on each of its pages. Words or numbers
// that change sides from a page to the next, as a book's outer corners do, are a strand each side.
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import type { Piece, Running } from "./running.ts";
import { faceReader } from "./text.ts";
import type { Face } from "./types.ts";

/** A page's number as Word counts it, the words round it, and the count of pages after it where one is printed. */
export interface PageNumber {
  readonly before: string;
  readonly after: string;
  readonly roman: "lower" | "upper" | null;
  /** How far it is ahead of its page's place in the PDF. */
  readonly from: number;
  readonly total: { readonly between: string; readonly value: number; readonly after: string } | null;
}

/** A rule drawn across the page between its head or foot and its text. */
export interface HeadRule {
  /** Upper-case hex. */
  readonly color: string;
  readonly width: number;
  /** How far from the words' line it is, in points. */
  readonly gap: number;
}

export interface Strand {
  readonly side: "head" | "foot";
  /** As its first page prints it. */
  readonly text: string;
  /** Null for words that are the same on every page. */
  readonly number: PageNumber | null;
  readonly face: Face;
  /** Its baseline's distance from the page's top, for a head, or its foot. */
  readonly off: number;
  /** Where its start, its middle and its end stand on every page, from the page's left edge; null where they move. */
  readonly x0: number | null;
  readonly mid: number | null;
  readonly x1: number | null;
  /** The room it takes across the page. */
  readonly span: readonly [number, number];
  readonly pages: ReadonlyMap<number, Piece>;
  /** The rule on its side towards the page's text, on most of its pages. */
  readonly rule: HeadRule | null;
}

/** One place, within this many points. */
const STEADY = 1.5;
/** A rule this near the words of a head or a foot, in points, is theirs. */
const CLOSE = 14;

/** Where all of the places are one, that place. */
function steady(xs: readonly number[]): number | null {
  const [low, high] = [Math.min(...xs), Math.max(...xs)];
  return high - low <= STEADY ? (low + high) / 2 : null;
}

const middle = (p: Piece): number => (p.x0 + p.x1) / 2;
const still = (ps: readonly Piece[]): boolean =>
  [ps.map((p) => p.x0), ps.map(middle), ps.map((p) => p.x1)].some((xs) => steady(xs) !== null);

function numberOf(p: Piece): PageNumber | null {
  const n = p.number;
  if (n === null) return null;
  const digits = p.text.slice(n.before.length, p.text.length - n.after.length);
  return {
    before: n.before,
    after: n.after,
    roman: !n.roman ? null : digits === digits.toUpperCase() ? "upper" : "lower",
    from: n.value - p.page,
    total: n.total,
  };
}

/** The pieces that say one thing, the same words or a number in one form with one start, on pages of one size. */
function alike(pieces: readonly Piece[], counted: boolean, model: PdfModel): Piece[][] {
  const by = new Map<string, Piece[]>();
  for (const p of pieces) {
    const n = counted || p.number?.parted === true ? numberOf(p) : null;
    const key = `${model.pages[p.page - 1]?.size}|${n === null ? p.text : JSON.stringify(n)}`;
    by.set(key, [...(by.get(key) ?? []), p]);
  }
  return [...by.values()];
}

/** Pieces that stand at one place, or those of the odd pages and of the even ones where each stand at one. */
function sided(pieces: readonly Piece[]): Piece[][] {
  if (still(pieces)) return [[...pieces]];
  const halves = [1, 0].map((r) => pieces.filter((p) => p.page % 2 === r));
  return halves.every((h) => h.length > 0 && still(h)) ? halves : [[...pieces]];
}

/** The rule a page draws under a head's line, or over a foot's: a thin line half as wide as the page or more, close by. */
function ruleAt(p: Piece, model: PdfModel): HeadRule | null {
  const page = model.pages[p.page - 1];
  if (page === undefined || p.side === "edge") return null;
  const { w, h } = displaySize(page);
  const base = p.side === "head" ? p.off : h - p.off;
  const [low, high] = [base + 0.2 * p.size, base - 0.75 * p.size];
  for (const r of page.strokes) {
    if (r.x1 - r.x0 < w / 2 || r.bottom - r.top > 3) continue;
    const gap = p.side === "head" ? r.top - low : high - r.bottom;
    if (gap > -1 && gap <= CLOSE)
      return { color: r.color.replace(/^#/u, "").toUpperCase(), width: Math.max(0.25, r.bottom - r.top), gap: Math.max(0, gap) };
  }
  return null;
}

/** The file's strands. Words down a page's edge are none: a header or a footer has no such line. */
export function strandsOf(running: Running, model: PdfModel): Strand[] {
  const face = faceReader(model);
  return running.parts.flatMap((part) => {
    if (part.side === "edge") return [];
    const { side } = part;
    return alike(part.pieces, part.counts !== null, model)
      .flatMap(sided)
      .flatMap((ps): Strand[] => {
        const [first] = [...ps].sort((a, b) => a.page - b.page);
        if (first === undefined) return [];
        const rules = ps.flatMap((p) => ruleAt(p, model) ?? []);
        const offs = ps.map((p) => p.off).sort((a, b) => a - b);
        return [
          {
            side,
            text: first.text,
            number: part.counts !== null || first.number?.parted === true ? numberOf(first) : null,
            face: face(first.drawn),
            off: offs[Math.floor(offs.length / 2)] ?? first.off,
            x0: steady(ps.map((p) => p.x0)),
            mid: steady(ps.map(middle)),
            x1: steady(ps.map((p) => p.x1)),
            span: [Math.min(...ps.map((p) => p.x0)), Math.max(...ps.map((p) => p.x1))],
            pages: new Map(ps.map((p) => [p.page, p])),
            rule: 2 * rules.length > ps.length ? (rules[0] ?? null) : null,
          },
        ];
      });
  });
}
