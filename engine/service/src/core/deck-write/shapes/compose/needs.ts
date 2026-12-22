// What a composed op's card parts need at one scale: each part's cards drawn into a copy of the draft at their cell
// widths and measured by core/fit; text i of every card in a row or grid on one shared line
// (line-up.ts's rooms); a figure at the largest size that keeps it on one line; and the height the part needs, its
// title above it. A heading or label that breaks with one short word alone on its last line is named; where a card's
// text does, every card's takes up to a point less, if that leaves fewer so.
import type { Box, Emu } from "@agentic-office/types";
import { brokenWord, fitShare, letterEm, roomShare, shortEnd, type BodyLayout } from "../../../fit/index.ts";
import { measured, rooms, SLACK, type LineKit, type Rooms } from "../line-up.ts";
import type { SpSpec } from "../xml.ts";
import {
  asideOf,
  cardSpec,
  chipBox,
  chipOnly,
  frameOf,
  saidIn,
  SIDE_GAP,
  wordsOf,
  type Frame,
  type Look,
} from "./card.ts";
import { cellWidth, gapOf, type Part } from "./grid.ts";
import { BASE, floorAt, GAP, IN, pt, STAT_CAP } from "./looks.ts";
import type { Piece } from "./pieces.ts";
import { chipsBeside } from "./beside.ts";
import { titleSpec } from "./titles.ts";
import { lineWidth, ONE_LINE, oneLineSize } from "./widths.ts";

/** A card at least this wide among others puts its marker beside its text, as a row of a list does; a narrower one,
 * or a part's only card (a panel), above it. */
const WIDE = 4.5 * IN;
/**
 * A part's only card this wide is a banner, its marker beside its text, as a marker above the text costs a banner a
 * line's height.
 */
const BANNER = 9 * IN;
/**
 * A list this wide sets each row's heading in a column beside its text, when every heading fits a third of it on one
 * line: a row is then one line shorter, and five rows take larger type.
 */
const LIST_SIDE = 8 * IN;
/** The figure of a banner beside its words, at scale 1 and at most: twice what stands over them in a narrower card. */
const BANNER_STAT = 60;
const BANNER_CAP = 88;
/** The most of a banner's width its figure takes. */
const FIGURE_SHARE = 0.45;
/** A heading's line, as tall as Carlito's and Lato's ascent and descent need. */
const LINE = 1.25 * 12_700;

export interface Sized {
  readonly part: Part;
  readonly x: number;
  readonly w: number;
  readonly cell: number;
  readonly looks: readonly Look[];
  readonly frames: readonly Frame[];
  /** Each card's paragraphs' space after, so text i starts level across a row's cards. */
  readonly after: readonly (readonly (number | null)[])[];
  /** The tallest card's height, as its text needs. */
  readonly card: number;
  /** What the words of the tallest card beside each need, its own in a column: cards side by side have them level. */
  readonly beside: readonly number[];
  /** The share of a card its words take at most, which the cards were sized by (clearShare). */
  readonly share: number;
  readonly title: number;
  /** A badge's half above the cards' top. */
  readonly overhang: number;
  readonly natural: number;
  readonly widows: readonly string[];
  /** A word of a card is wider than it, and breaks inside itself. */
  readonly broken: boolean;
}

export interface PartAt {
  readonly part: Part;
  readonly x: number;
  readonly w: number;
}

/** A card's words clear the fit's band by the band again: sized to its edge, a corner's rounding tipped them over. */
const clearShare = (l: BodyLayout): number => roomShare(l) * fitShare(l.metrics);

/** The height a laid-out text needs in its box, by its fit's band. */
const needed = (l: BodyLayout): number => Math.ceil(l.needs / roomShare(l)) + SLACK;

/**
 * Heading and label lines that break a word inside itself, a word wider than its card, or end on one short word:
 * "Net saving from year / 2"; each with what keeps it whole.
 */
function widowsOf(ls: readonly BodyLayout[], ps: readonly Piece[]): string[] {
  const out: string[] = [];
  for (const [c, l] of ls.entries()) {
    const p = ps[c];
    if (p === undefined) continue;
    for (const [i, w] of wordsOf(p.s, p.slots, false).entries()) {
      if (w.part !== "label" && w.part !== "heading") continue;
      const text = saidIn(p.s, p.slots, w).text;
      const counts = l.counts[i] ?? [];
      const last = counts.at(-1) ?? 0;
      const broken = brokenWord(text, counts);
      if (broken !== null)
        out.push(
          `"${text}" breaks "${broken}" inside the word, which is wider than its card: a shorter word keeps it whole`,
        );
      else if (counts.length > 1 && last <= (letterEm(text.slice(-1)) === null ? 4 : 1))
        out.push(
          `"${text}" leaves "${text.slice(-last).trim()}" alone on its last line: a shorter line keeps it whole`,
        );
    }
  }
  return out;
}

/** Whether a word of these boxes is wider than its own and breaks inside itself. */
export const breaksIn = (ls: readonly BodyLayout[], paras: (box: number) => readonly { readonly text: string }[]): boolean =>
  ls.some((l, i) => paras(i).some((p, j) => brokenWord(p.text, l.counts[j] ?? []) !== null));

interface Pending {
  readonly at: PartAt;
  readonly pieces: readonly Piece[];
  readonly looks: Look[];
  readonly frames: Frame[];
  readonly specs: SpSpec[];
  readonly title: SpSpec | null;
}

/** The width of a wide list's heading column at scale k, or 0 when its rows keep their headings above their text. */
function sideOf(p: Part, pieces: readonly Piece[], cell: number, k: number, face: string): number {
  if (p.arrange !== "column" || cell < LIST_SIDE) return 0;
  const plain = pieces.every(
    (q) =>
      q.slots.heading !== null &&
      q.s.paragraphs.length > 0 &&
      q.slots.label === null &&
      q.slots.stat === null &&
      q.slots.chip === null &&
      q.slots.bar === null,
  );
  if (!plain) return 0;
  const size = pt(BASE.heading, k);
  const widest = Math.max(
    ...pieces.map((q) => lineWidth(face, q.slots.heading?.text ?? "", { bold: true, pt: size })),
  );
  const w = Math.ceil(widest / ONE_LINE) + SIDE_GAP;
  return w <= cell / 3 ? w : 0;
}

/**
 * Whether a card holds a figure. Only the cards of a row that do, or those that do not, have their words level: a
 * heading given a figure's height stood far from its own text.
 */
const hasFigure = (q: Piece): boolean => q.slots.stat !== null;

/** The figure of a part's only card as wide as the slide, beside its words: its size, and its column's width; null for others. */
function bannerOf(p: Part, pieces: readonly Piece[], cell: number, k: number, face: string): { readonly pt: number; readonly w: number } | null {
  const [q] = pieces;
  const figure = q?.slots.stat?.text;
  if (q === undefined || figure === undefined || pieces.length > 1 || cell < BANNER) return null;
  if (q.slots.bar !== null || (q.s.paragraphs.length === 0 && q.slots.heading === null)) return null;
  const most = Math.min(BANNER_CAP, pt(BANNER_STAT, k));
  const size = oneLineSize(face, [figure], cell * FIGURE_SHARE - SIDE_GAP, true, most);
  return { pt: size, w: Math.ceil(lineWidth(face, figure, { bold: true, pt: size }) / ONE_LINE) + SIDE_GAP };
}

/** A card part's looks, frames and specs at scale k, its cells `cell` wide. */
function pending(
  at: PartAt,
  pieces: readonly Piece[],
  k: number,
  textPt: number,
  face: string,
  h: number,
  tight: boolean,
): Pending {
  const p = at.part;
  const cell = cellWidth(p, at.w, GAP, k);
  const markerLeft =
    p.arrange === "column" || (cell >= WIDE && p.pieces.length > 1) || cell >= BANNER;
  const banner = bannerOf(p, pieces, cell, k, face);
  const side = banner?.w ?? sideOf(p, pieces, cell, k, face);
  const base = pieces.map((q) => ({
    k,
    textPt,
    statPt: pt(BASE.stat, k),
    tone: q.tone,
    fill: q.fill,
    colors: q.colors,
    markerLeft,
    tight,
    list: p.arrange === "column",
    side,
  }));
  const framed = (beside: boolean): Frame[] => pieces.map((q, i) => frameOf(q.s, q.slots, base[i] as Look, cell, beside));
  const above = framed(false);
  const frames0 = chipsBeside(pieces, base, above, cell, face) ? framed(true) : above;
  const bottom = Math.max(...frames0.map((f) => f.bottom));
  const frames =
    p.arrange === "column"
      ? frames0
      : frames0.map((f, i) => {
          const like = pieces.map((q) => hasFigure(q) === hasFigure(pieces[i] as Piece));
          return { ...f, top: Math.max(...frames0.filter((_, n) => like[n]).map((g) => g.top)), bottom };
        });
  const text = Math.min(...frames.map((f) => cell - f.left - f.right));
  const lead = Math.max(...frames.map((f) => f.lead));
  const stats = pieces.flatMap((q) => (q.slots.stat === null ? [] : [q.slots.stat.text]));
  const most = Math.min(pt(BASE.stat, k), STAT_CAP);
  // A figure of several words takes a second line before it is smaller than a heading, so long as each word stays whole.
  const least = oneLineSize(face, stats.flatMap((t) => t.split(/\s+/u)), text - lead, true, Math.min(most, pt(BASE.heading, k)));
  const statPt = Math.max(least, oneLineSize(face, stats, text - lead, true, most));
  const looks = base.map((l) => ({ ...l, statPt: banner?.pt ?? statPt }));
  const box: Box = {
    x: 0 as Emu,
    y: 0 as Emu,
    w: Math.floor(cell) as Emu,
    h: Math.floor(h) as Emu,
  };
  const specs = pieces.map((q, i): SpSpec => {
    const look = looks[i] as Look;
    const sp = cardSpec(q.s, q.slots, look, { id: 2 + i, box, frame: frames[i] as Frame });
    // A chip alone draws no card; its words are measured, as a box with no paragraph is not.
    if (!chipOnly(q.s, q.slots)) return sp;
    const chip = q.slots.chip ?? { text: "" };
    return {
      ...sp,
      paras: [
        { ...chip, sizePt: pt(BASE.chip, k), bold: true, color: look.tone.ink, align: "l" },
      ],
    };
  });
  const title = p.title === null ? null : titleSpec(p.title, at.w, k);
  return { at, pieces, looks, frames, specs, title };
}

/** The paragraph a piece's figure is, or -1. */
const figureAt = (q: Piece, look: Look | undefined): number =>
  wordsOf(q.s, q.slots, (look?.side ?? 0) > 0).findIndex((w) => w.part === "stat");

/**
 * Text i of the cards side by side on shared lines, those that open alike together: a row's cards, a grid's row by
 * row; none in a column.
 */
function linedOf(
  q: Pending,
  ls: readonly BodyLayout[],
): (Pick<Rooms, "after"> & { readonly texts: readonly number[] }) | null {
  const p = q.at.part;
  if (p.arrange === "column") return null;
  const across = p.arrange === "grid" ? p.columns : ls.length;
  const sharing = new Map<string, number[]>();
  ls.forEach((_, i) => {
    const key = `${Math.floor(i / across)} ${hasFigure(q.pieces[i] as Piece)}`;
    sharing.set(key, [...(sharing.get(key) ?? []), i]);
  });
  const after: (readonly (number | null)[])[] = ls.map(() => []);
  const texts: number[] = ls.map(() => 0);
  for (const own of sharing.values()) {
    const level = (i: number): boolean => own.some((n) => figureAt(q.pieces[n] as Piece, q.looks[n]) > i);
    const r = rooms(own.map((n) => ls[n] as BodyLayout), level);
    own.forEach((n, j) => {
      after[n] = r.after[j] ?? [];
      texts[n] = r.text;
    });
  }
  return { after, texts };
}

function sizedOf(
  q: Pending,
  ls: readonly BodyLayout[],
  tl: BodyLayout | null,
  sent: number | null | undefined,
): Sized {
  const p = q.at.part;
  const lined = linedOf(q, ls);
  // needs counts a box's insets: a card's are its frame's. A chip alone is its pill, which holds no text.
  const tall = ls.map((l, i): { readonly card: number; readonly words: number } => {
    const f = q.frames[i] as Frame;
    const look = q.looks[i] as Look;
    const { s, slots } = q.pieces[i] as Piece;
    const chip = chipBox(look.k, 0).h;
    if (chipOnly(s, slots)) return { card: chip, words: chip };
    const text = lined === null ? l.needs - f.top - f.bottom : (lined.texts[i] ?? 0);
    // A marker beside the text holds the card open to its own height and padding; so does what a side column holds.
    const marker = look.markerLeft && f.marker > 0 ? f.marker + 2 * f.vpad : 0;
    const figure = look.side > 0 && asideOf(slots) === "stat";
    const aside = look.side === 0 ? 0 : (figure ? look.statPt : pt(BASE.heading, look.k)) * LINE;
    const of = (words: number): number =>
      Math.max(Math.ceil((words + f.top + f.bottom) / clearShare(l)) + SLACK, marker);
    const card = of(Math.max(text, aside));
    // A figure stands in the middle of its card, and the words beside it are centred by their own height.
    return { card, words: figure ? of(text) : card };
  });
  const heights = tall.map((x) => x.card);
  const card = Math.max(...heights);
  const n = p.pieces.length;
  const across = p.arrange === "grid" ? p.columns : p.arrange === "column" ? 1 : n;
  const down = Math.ceil(n / across);
  const inRow = (i: number): number[] => {
    const from = i - (i % across);
    return tall.slice(from, from + across).map((x) => x.words);
  };
  const badge = q.pieces.some((x) => x.slots.badge !== null);
  const overhang = badge ? Math.round(0.15 * IN * Math.min(q.looks[0]?.k ?? 1, 1.2)) : 0;
  const title = tl === null ? 0 : needed(tl) + Math.round(GAP / 2);
  return {
    part: p,
    x: q.at.x,
    w: q.at.w,
    cell: cellWidth(p, q.at.w, GAP, q.looks[0]?.k ?? 1),
    looks: q.looks,
    frames: q.frames,
    after: lined === null ? ls.map(() => []) : lined.after,
    card,
    beside: tall.map((_, i) => Math.max(...inRow(i))),
    share: Math.min(...ls.map(clearShare)),
    title,
    overhang,
    natural: title + overhang + down * card + (down - 1) * gapOf(p, sent, GAP, overhang),
    widows: (q.looks[0]?.side ?? 0) > 0 ? [] : widowsOf(ls, q.pieces),
    broken: breaksIn(ls, (i) => q.specs[i]?.paras ?? []),
  };
}

/** What every card's text is tried at, in points under the scale's, so that none ends on one short word. */
const LESS: readonly number[] = [0.5, 1];

interface Tried {
  readonly all: readonly Pending[];
  readonly ls: readonly BodyLayout[];
  /** How many of the cards' texts end on one short word. */
  readonly alone: number;
}

/** The parts' specs, each part's cards then its title, measured; or why they could not be. */
function tried(kit: LineKit, all: readonly Pending[]): Tried | string {
  const specs = all.flatMap((q) => [...q.specs, ...(q.title === null ? [] : [q.title])]);
  const ls = specs.length === 0 ? [] : measured(kit, specs);
  if (typeof ls === "string") return ls;
  const words = all.flatMap((q) => [
    ...q.pieces.map((x, i) => wordsOf(x.s, x.slots, (q.looks[i]?.side ?? 0) > 0)),
    ...(q.title === null ? [] : [[]]),
  ]);
  const alone = specs.reduce((n, s, i) => {
    const short = s.paras.filter(
      (p, j) => words[i]?.[j]?.part === "text" && shortEnd(p.text, ls[i]?.counts[j] ?? []) !== null,
    );
    return n + short.length;
  }, 0);
  return { all, ls, alone };
}

/** Every card part at scale k, measured together; or why the text could not be measured. */
export function cardNeeds(
  kit: LineKit,
  parts: readonly PartAt[],
  pieces: readonly Piece[],
  k: number,
  face: string,
  h: number,
  sent: number | null | undefined,
  tight = false,
): Sized[] | string {
  const floor = floorAt(kit.w, k);
  const triedAt = (textPt: number): Tried | string =>
    tried(
      kit,
      parts.map((at) =>
        pending(
          at,
          at.part.pieces.map((j) => pieces[j] as Piece),
          k,
          textPt,
          face,
          h,
          tight,
        ),
      ),
    );
  const full = pt(BASE.text, k);
  let best = triedAt(full);
  for (const less of LESS) {
    if (typeof best === "string" || best.alone === 0 || full - less < floor) break;
    const next = triedAt(full - less);
    if (typeof next !== "string" && next.alone < best.alone) best = next;
  }
  if (typeof best === "string") return best;
  const { all, ls } = best;
  let at = 0;
  return all.map((q) => {
    const own = ls.slice(at, at + q.specs.length);
    at += q.specs.length;
    const tl = q.title === null ? null : (ls[at++] ?? null);
    return sizedOf(q, own, tl, sent);
  });
}
