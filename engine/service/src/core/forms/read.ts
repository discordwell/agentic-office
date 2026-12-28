// What each piece of a deck's slides is for, read from the slides alone, since most decks draw their look on the slides
// and name nothing: the ground behind everything, the title, the texts, the repeated units, tables, charts and pictures,
// the footer, date and slide number, and what is drawn again and again or frames the slide, which is the deck's own.
// What is left is of the old deck's subject: a drawing, an arrow on a picture.
import type { DeckModel, SlideModel } from "../pml/index.ts";
import { drawingOf, labelsOf, withoutDiagram, type Drawing } from "./drawing.ts";
import { around, bottom, holds, IN, near, right, sameBox, seenOn, wordsIn, type Seen } from "./seen.ts";
import { unitsOf, type Units } from "./units.ts";

export interface Read {
  readonly slide: SlideModel;
  readonly index: number;
  /** A shape or picture that covers the slide behind the rest. */
  readonly ground: Seen | null;
  readonly title: Seen | null;
  /** Whether its title stands where most slides have theirs. */
  readonly usual: boolean;
  readonly subtitle: Seen | null;
  readonly texts: readonly Seen[];
  readonly units: Units | null;
  readonly tables: readonly Seen[];
  readonly charts: readonly Seen[];
  readonly pictures: readonly Seen[];
  /** The room of a drawing of the old subject, in whose stead a new slide has its content; null for none. */
  readonly drawing: Drawing | null;
  readonly foot: Readonly<Partial<Record<"ftr" | "dt" | "sldNum", Seen>>>;
  /** What the deck draws, back to front: bands, lines, logos. */
  readonly kept: readonly Seen[];
  /** What is of the old subject and has no place of its own. */
  readonly left: readonly Seen[];
}

const FOOT = { ftr: "ftr", dt: "dt", sldNum: "sldNum" } as const;
const isFoot = (t: string | undefined): t is keyof typeof FOOT => t !== undefined && t in FOOT;
const area = (s: Seen): number => s.box.w * s.box.h;
/** The share of the slide a picture or a table takes that has a place; a smaller one is a mark or a part of a drawing. */
const PICTURE = 0.04;
const digits = /^[^\p{L}]*\d{1,3}(?:\s*\/\s*\d{1,3})?[^\p{L}\d]*$/u;
const letters = (s: Seen): number => (s.look?.words.match(/\p{L}/gu) ?? []).length;
const DATE = /^\W*(?:\d{1,2}[./ -])?(?:\p{L}{3,12}\.? |\d{1,2}[./-])(?:\d{1,2},? )?\d{4}\W*$/u;

/** The most letters of a mark the deck draws over its slides' content. */
const MARK = 40;
/** The most letters of a name that some of its slides have at their edge. */
const HEAD = 20;

/**
 * Whether what a slide says where its content stands is said there again, not drawn by the deck: the two ways weighed on
 * three slides, one of them lit on each, or an agenda shown once a part. The deck's own words there, a draft's mark, are
 * few, on most of its slides and in one look. `same`: the pieces of those words in that place, on any slide.
 */
function isSaid(cy: number, slides: number, s: Seen, same: readonly Seen[]): boolean {
  const middle = s.box.y + s.box.h / 2;
  if (!/[\p{L}\p{N}]/u.test(wordsIn(s.piece))) return false;
  const on = new Set(same.map((o) => o.index)).size;
  // At the edge a deck has its name or its part's: a sentence there, on fewer slides than half, is said.
  if (middle < cy * 0.16 || middle > cy * 0.86) return wordsIn(s.piece).length > HEAD && on < slides / 2;
  return wordsIn(s.piece).length > MARK || on < Math.max(3, slides / 2) || same.some((o) => o.draws !== s.draws || o.look?.rgb !== s.look?.rgb);
}

/**
 * Whether the deck draws again and again what these slides show, not one drawing built up on slides that follow each
 * other; `wide`, a picture as large as a photo, is its design at three places apart, a photo shown again at two.
 */
function recurs(on: ReadonlySet<number>, slides: number, wide: boolean): boolean {
  const places = [...on].filter((i) => !on.has(i - 1)).length;
  return on.size > 1 && (on.size * 2 >= slides || places > (wide ? 2 : 1));
}

/** The pieces that stand with the same drawing, words and box on two slides or more, or whose picture two slides show. */
function repeated({ cx, cy }: DeckModel["size"], all: readonly (readonly Seen[])[]): ReadonlySet<Seen> {
  const groups = new Map<string, Seen[]>();
  for (const s of all.flat()) groups.set(wordsIn(s.piece), [...(groups.get(wordsIn(s.piece)) ?? []), s]);
  const out = new Set<Seen>();
  for (const g of groups.values())
    for (const s of g) {
      const logo = s.piece.picture !== null && s.piece.picture.media !== null;
      const same = g.filter((o) => sameBox(o.box, s.box));
      const on = new Set(g.filter((o) => o.draws === s.draws && (logo || same.includes(o))).map((o) => o.index));
      if (recurs(on, all.length, logo && area(s) >= PICTURE * cx * cy) && !isSaid(cy, all.length, s, same)) out.add(s);
    }
  return out;
}

interface Deck {
  readonly deck: DeckModel;
  readonly slides: readonly (readonly Seen[])[];
  readonly again: ReadonlySet<Seen>;
  /** The top left of the place where most slides have their title; null where they agree on none. */
  readonly titleAt: { readonly x: number; readonly y: number; readonly sizePt: number } | null;
}

const isWords = (s: Seen): boolean => s.look !== null && s.piece.table === null;
const inFoot = (d: Deck["deck"], s: Seen): boolean =>
  s.box.y > d.size.cy * 0.86 && (s.look?.sizePt ?? 99) <= 14 && s.box.h < IN;

/** Where most slides put the largest of their words in the upper third, by the slides that agree on it. */
function titlePlace(deck: DeckModel, slides: readonly (readonly Seen[])[]): Deck["titleAt"] {
  const heads = slides.flatMap((ps) => {
    const upper = ps.filter((p) => isWords(p) && p.box.y < deck.size.cy * 0.34 && letters(p) > 2);
    const top = upper.sort((a, b) => (b.look?.sizePt ?? 0) - (a.look?.sizePt ?? 0) || a.box.y - b.box.y)[0];
    return top === undefined ? [] : [top];
  });
  const at = heads
    .map((h) => ({ h, n: heads.filter((o) => near(o.box.y, h.box.y, 0.15) && o.look?.sizePt === h.look?.sizePt).length }))
    .sort((a, b) => b.n - a.n)[0];
  return at === undefined || at.n < 2 ? null : { x: at.h.box.x, y: at.h.box.y, sizePt: at.h.look?.sizePt ?? 0 };
}

function titleOf(d: Deck, ps: readonly Seen[]): Seen | null {
  const own = ps.find((p) => p.piece.placeholder?.type === "title" || p.piece.placeholder?.type === "ctrTitle");
  if (own?.look != null) return own;
  const words = ps.filter((p) => isWords(p) && !inFoot(d.deck, p) && letters(p) > 1 && !(p.piece.placeholder !== null && p.look?.marked === true));
  const at = d.titleAt;
  const habit = at === null ? undefined : words.find((p) => near(p.box.y, at.y, 0.15) && p.look?.sizePt === at.sizePt);
  if (habit !== undefined) return habit;
  const top = [...words].sort((a, b) => (b.look?.sizePt ?? 0) - (a.look?.sizePt ?? 0) || a.box.y - b.box.y)[0];
  const next = words.filter((p) => p !== top).map((p) => p.look?.sizePt ?? 0);
  return top !== undefined && (top.look?.sizePt ?? 0) >= 20 && (top.look?.sizePt ?? 0) > Math.max(0, ...next) ? top : null;
}

/** Whether a piece no other slide draws frames the slide: it runs along an edge, a side or its title, says and points at nothing. */
function frames(d: Deck, s: Seen, title: Seen | null, content: readonly Seen[]): boolean {
  const { cx, cy } = d.deck.size;
  const b = s.box;
  if (onEdge(d, s)) return true;
  if (wordsIn(s.piece) !== "" || s.points) return false;
  if (b.w >= cx * 0.7 || b.h >= cy * 0.7) return true;
  if (content.some((c) => c !== s && holds(b, c.box))) return true;
  if (title === null) return content.length < 4;
  const thin = Math.min(b.w, b.h) < 0.2 * IN;
  const t = title.box;
  const beside = b.x < right(t) + 0.6 * IN && right(b) > t.x - 0.6 * IN && b.y < bottom(t) + 0.8 * IN && bottom(b) > t.y - 1.2 * IN;
  return (thin && beside) || content.length < 4;
}

/** Whether the piece reaches an edge of the slide. */
function onEdge(d: Deck, { box: b }: Seen): boolean {
  const { cx, cy } = d.deck.size;
  return b.x <= 0.05 * IN || b.y <= 0.05 * IN || right(b) >= cx - 0.05 * IN || bottom(b) >= cy - 0.05 * IN;
}

type Sorted = { -readonly [K in "texts" | "tables" | "charts" | "pictures" | "kept" | "left"]: Seen[] };

function footOf(d: Deck, ps: readonly Seen[]): Read["foot"] {
  const out: { ftr?: Seen; dt?: Seen; sldNum?: Seen } = {};
  for (const p of ps) {
    const type = p.piece.placeholder?.type;
    if (isFoot(type)) {
      out[type] ??= p;
      continue;
    }
    if (p.piece.placeholder !== null || p.look === null || !inFoot(d.deck, p)) continue;
    const field = p.piece.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "field" && r.type === "slidenum")) === true;
    if (field || digits.test(p.look.words)) out.sldNum ??= p;
    else if (DATE.test(p.look.words)) out.dt ??= p;
    else if (d.again.has(p)) out.ftr ??= p;
  }
  return out;
}

/**
 * A text right under the title, smaller, of one line or two, at its left or on its middle; on a slide whose title stands
 * where the others' do not, as a cover's, its one other text of a few lines, however high its box is.
 */
function subtitleOf(title: Seen | null, texts: readonly Seen[], usual: boolean, alone: boolean): Seen | null {
  const own = texts.find((p) => p.piece.placeholder?.type === "subTitle");
  if (own !== undefined || title === null) return own ?? null;
  const [only] = texts;
  if (!usual && alone && texts.length === 1 && only?.look != null && only.look.paragraphs <= 3 && !only.look.words.includes("•") && only.look.sizePt < (title.look?.sizePt ?? 0) && only.box.y >= title.box.y + title.box.h * 0.4) return only;
  const t = title.box;
  const under = texts.filter(
    (p) =>
      (p.look?.paragraphs ?? 9) <= 2 && (p.look?.sizePt ?? 99) < (title.look?.sizePt ?? 0) && p.look?.words.includes("•") !== true &&
      p.box.y >= t.y + t.h * 0.4 && p.box.y <= bottom(t) + (texts.length < 4 ? 1 : 0.4) * IN && p.box.h < 1.2 * IN &&
      (near(p.box.x, t.x, 0.3) || near(p.box.x + p.box.w / 2, t.x + t.w / 2, 0.3)),
  );
  return under.sort((a, b) => a.box.y - b.box.y)[0] ?? null;
}

/** Units that are pictures with words to each, as people are shown, have a place for each picture and text instead. */
function drawnUnits(pieces: readonly Seen[]): Units | null {
  const units = unitsOf(pieces);
  const box = units?.units[0] === undefined ? null : around(units.units[0].map((s) => s.box));
  return box === null || units?.units[0]?.some((s) => s.piece.picture !== null && s.box.w * s.box.h > box.w * box.h * 0.25) === true ? null : units;
}

function readSlide(d: Deck, ps: readonly Seen[], slide: SlideModel, index: number): Read {
  const size = d.deck.size.cx * d.deck.size.cy;
  const covers = (p: Seen): boolean => p.box.w >= d.deck.size.cx * 0.97 && p.box.h >= d.deck.size.cy * 0.97;
  const ground = ps.find((p) => covers(p) && p.look === null && p.piece.placeholder === null && (p.piece.picture !== null || typeof p.piece.fill === "object")) ?? null;
  const foot = footOf(d, ps);
  const feet = new Set(Object.values(foot));
  const title = titleOf(d, ps.filter((p) => !feet.has(p)));
  const rest = ps.filter((p) => p !== ground && p !== title && !feet.has(p) && !isFoot(p.piece.placeholder?.type));
  const own = rest.filter((p) => p.piece.placeholder === null && !d.again.has(p) && p.piece.table === null && p.piece.kind !== "chart");
  const units = withoutDiagram(d.deck, drawnUnits(own), own);
  const inUnits = new Set(units === null ? [] : [...units.units.flat(), ...units.joins]);
  const strays = new Set(units?.strays ?? []);
  const sorted: Sorted = { texts: [], tables: [], charts: [], pictures: [], kept: [], left: [] };
  const content = rest.filter((p) => !d.again.has(p) && (p.look !== null || p.piece.kind !== "shape"));
  for (const p of rest) {
    if (inUnits.has(p)) continue;
    if (p.piece.table !== null) (area(p) >= PICTURE * size ? sorted.tables : sorted.left).push(p);
    else if (p.piece.kind === "chart") sorted.charts.push(p);
    else if (p.piece.placeholder !== null) (p.piece.picture !== null ? sorted.pictures : p.look === null ? sorted.left : sorted.texts).push(p);
    else if (d.again.has(p)) sorted.kept.push(p);
    else if (strays.has(p)) sorted.left.push(p);
    else if (p.piece.picture !== null) (area(p) >= PICTURE * size ? sorted.pictures : sorted.left).push(p);
    else if (p.look !== null) (/[\p{L}\p{N}]/u.test(p.look.words) ? sorted.texts : sorted.kept).push(p);
    else if ((p.piece.kind === "shape" || p.piece.kind === "connector") && frames(d, p, title, content)) sorted.kept.push(p);
    else sorted.left.push(p);
  }
  const usual = title !== null && d.titleAt !== null && near(title.box.y, d.titleAt.y, 0.15) && title.look?.sizePt === d.titleAt.sizePt;
  const alone = units === null && sorted.tables.length + sorted.charts.length + sorted.pictures.length === 0;
  const under = (): Seen | null => subtitleOf(title, sorted.texts, usual || d.titleAt === null, alone);
  const first = under();
  const loose = [...sorted.texts, ...sorted.kept, ...sorted.left].filter((p) => p !== first && !d.again.has(p));
  const labels = new Set(labelsOf(d.deck, sorted.texts.filter((p) => p !== first), [...loose, ...sorted.pictures]));
  const drawn = labels.size === 0 ? [] : loose.filter((p) => labels.has(p) || (p.look === null && !onEdge(d, p) && p.piece.placeholder === null));
  const gone = new Set(drawn);
  for (const k of ["texts", "kept", "left"] as const) sorted[k] = sorted[k].filter((p) => !gone.has(p));
  sorted.left.push(...drawn);
  const subtitle = under();
  const others = [...sorted.texts, ...sorted.tables, ...sorted.charts, ...sorted.pictures].filter((p) => p !== subtitle);
  const drawing = units !== null || sorted.tables.length + sorted.charts.length > 0 ? null : drawingOf(d.deck, title, drawn, others);
  return { slide, index, ground, title, usual, subtitle, units, drawing, foot, ...sorted, texts: sorted.texts.filter((p) => p !== subtitle) };
}

/** Every slide of the deck, read. */
export function readSlides(deck: DeckModel, source: (s: SlideModel) => string): Read[] {
  const slides = deck.slides.map((s, i) => seenOn(deck, s, i, source(s)));
  const d: Deck = { deck, slides, again: repeated(deck.size, slides), titleAt: titlePlace(deck, slides) };
  return deck.slides.map((s, i) => readSlide(d, slides[i] ?? [], s, i));
}
