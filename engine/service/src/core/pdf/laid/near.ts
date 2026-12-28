// What a page has round a place where a person clicks: the size and typeface of its words there, and a printed box.
import type { LaidAt, ObjRef, Rect } from "@agentic-office/types";
import { styleNamed } from "../fill/lend.ts";
import type { ObjectDoc, PdfValue } from "../objects/index.ts";
import type { Style } from "../print/shelf.ts";
import type { PageModel, TextLine } from "../read/index.ts";
import { arrayAt, at as keyAt, nameAt, numAt } from "../read/values.ts";

/** Words typed onto a page are no smaller and no larger than these, whatever is printed near by. */
const [LEAST, MOST] = [6, 16];
const USUAL = 11;
/** Farther than this from the place, in points, a line says nothing of it. */
const FAR = 120;

const away = (r: Rect, at: LaidAt): number =>
  Math.hypot(Math.max(r.x0 - at.x, 0, at.x - r.x1), 2 * Math.max(r.top - at.top, 0, at.top - r.bottom));

/** The size most of a page's letters are set in. */
function usualSize(lines: readonly TextLine[]): number {
  const count = new Map<number, number>();
  for (const s of lines.flatMap((l) => l.spans)) {
    const size = Math.round(s.size * 2) / 2;
    count.set(size, (count.get(size) ?? 0) + s.text.length);
  }
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? USUAL;
}

/** The flags of a font's descriptor that tell its kind (ISO 32000-1 table 123). */
const [FIXED, SERIF] = [1, 2];

/** What kind of typeface a page's font is, by its name and by what its descriptor says. */
function styleOf(doc: ObjectDoc, ref: ObjRef | null): Pick<Style, "serif" | "fixed"> {
  if (ref === null) return { serif: false, fixed: false };
  const font: PdfValue = { t: "ref", v: ref };
  const inner = arrayAt(doc, font, "DescendantFonts")[0] ?? font;
  const flags = numAt(doc, keyAt(doc, inner, "FontDescriptor"), "Flags") ?? 0;
  const named = styleNamed(nameAt(doc, font, "BaseFont") ?? "");
  return { serif: named.serif || (flags & SERIF) !== 0, fixed: named.fixed || (flags & FIXED) !== 0 };
}

/** The size and style for words at a place: those of the line nearest to it that is no heading, else the page's usual ones. */
export function wordsNear(doc: ObjectDoc, page: PageModel, at: LaidAt): { readonly size: number; readonly style: Style } {
  const lines = page.lines.filter((l) => l.dir === 0 && !l.invisible && l.aslant !== true && l.spans.length > 0);
  const usual = usualSize(lines);
  const near = lines
    .map((l) => ({ l, by: away(l.rect, at) }))
    .filter(({ l, by }) => by < FAR && (l.spans[0]?.size ?? 0) <= usual * 1.25)
    .sort((a, b) => a.by - b.by)[0]?.l;
  const span = near?.spans[0];
  const { serif, fixed } = styleOf(doc, span?.font ?? null);
  return { size: Math.min(MOST, Math.max(LEAST, span?.size ?? usual)), style: { bold: false, italic: false, serif, fixed } };
}

/** A printed box to tick is this large, in points, and nearly as high as wide. */
const [SMALL, LARGE] = [5, 30];
const EVEN = 0.6;
/** A line is thinner than this. */
const THIN = 3;
/** Letters that are a box. */
const BOX = /[\u25a1\u2610\u274f\u2751\u25a2\u2751\u2752\u2750]/u;

/** The printed box round a place, from the lines a page draws or a letter that is one; null where none is. */
export function boxRound(page: PageModel, at: LaidAt): Rect | null {
  const inside = (r: Rect): boolean => at.x >= r.x0 - 1 && at.x <= r.x1 + 1 && at.top >= r.top - 1 && at.top <= r.bottom + 1;
  for (const l of page.lines)
    for (const s of l.spans)
      for (let k = 0; k < s.text.length; k++) {
        const r = { x0: s.xs[2 * k] ?? 0, x1: s.xs[2 * k + 1] ?? 0, top: s.rect.top, bottom: s.rect.bottom };
        if (BOX.test(s.text[k] ?? "") && inside(r)) return r;
      }
  const lines = page.strokes.filter((s) => s.open !== true);
  const across = lines.filter((s) => s.bottom - s.top < THIN && at.x >= s.x0 && at.x <= s.x1);
  const down = lines.filter((s) => s.x1 - s.x0 < THIN && at.top >= s.top && at.top <= s.bottom);
  const most = (xs: readonly number[]): number | undefined => (xs.length === 0 ? undefined : Math.max(...xs));
  const least = (xs: readonly number[]): number | undefined => (xs.length === 0 ? undefined : Math.min(...xs));
  const [top, bottom] = [
    most(across.map((s) => (s.top + s.bottom) / 2).filter((y) => y <= at.top)),
    least(across.map((s) => (s.top + s.bottom) / 2).filter((y) => y > at.top)),
  ];
  const [x0, x1] = [
    most(down.map((s) => (s.x0 + s.x1) / 2).filter((x) => x <= at.x)),
    least(down.map((s) => (s.x0 + s.x1) / 2).filter((x) => x > at.x)),
  ];
  if (top === undefined || bottom === undefined || x0 === undefined || x1 === undefined) return null;
  const [w, h] = [x1 - x0, bottom - top];
  return Math.min(w, h) >= SMALL && Math.max(w, h) <= LARGE && Math.min(w, h) / Math.max(w, h) >= EVEN ? { x0, top, x1, bottom } : null;
}
