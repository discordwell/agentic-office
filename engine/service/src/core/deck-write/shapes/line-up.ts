// Cards and timelines on shared lines. Centred in the whole box, a card's wrapped label pushes its figure below the
// other cards' figures, and a one-line date sits a line lower than its two-line neighbours. So the new shapes are drawn
// into a copy of the draft and measured by core/fit, as a new table's columns are: text i of every card gets the room
// of the tallest text i as space after it, the text starts at the top, and every card is as tall as the tallest text
// needs with even padding; a timeline's texts above the line, and those below, each get the height of the tallest, from
// the top. Each box is sized so its fit says fits (fitShare). A rounded card's corner is 0.1 in, as the default
// corner takes 0.26 in of a 2.7 in card's text width. core/fit lays text inside the preset's text rectangle, so a
// card's height holds that rectangle's inset at its top and bottom within the fit's band.
import type { Box, Emu } from "@agentic-office/types";
import { fitShare, layoutBody, type BodyLayout } from "../../fit/index.ts";
import { pieceAt, type SlideModel } from "../../pml/index.ts";
import { drawnWith } from "../table/measure.ts";
import type { DeckWork } from "../work.ts";
import type { Item } from "./told.ts";
import { spXml, type Px, type SpSpec } from "./xml.ts";

export interface LineKit {
  readonly w: DeckWork;
  readonly slide: SlideModel;
  readonly x: Px;
}
export interface Lined {
  readonly items: readonly Item[];
  /** The receipt line that says what was aligned. */
  readonly said: string;
}
export interface Laid {
  readonly items: readonly Item[];
  readonly lined: string | null;
}

/** Items lined up, or as they were with the reason their text could not be measured. */
export function linedOr(items: readonly Item[], r: Lined | string): Laid {
  return typeof r === "string"
    ? { items, lined: `  not lined up: ${r}` }
    : { items: r.items, lined: r.said };
}

/** A card's padding on each side: 0.25 in, or a tenth of a narrower card's width. */
const PAD = 228_600;
/** A rounded card's corner radius, and the inset of roundRect's text rectangle it makes on each side (1 - cos 45°). */
export const RADIUS: number = 91_440;
export const CORNER: number = Math.round(RADIUS * (1 - Math.SQRT1_2));
/** A rounded card's corner as the preset's adjust value, RADIUS at any size. */
export const adjOf = (b: Box): number =>
  Math.min(50_000, Math.round((RADIUS * 100_000) / Math.min(b.w, b.h)));
/** spcPts counts hundredths of a point. */
export const EMU_PER_SPC: number = 127;
/** EMU kept clear of a fit band's edge, so rounding never tips a sized box into may_overflow. */
export const SLACK: number = 2;

const inches = (e: number): string => (e / 914_400).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const lines = (n: number): string => `${n} line${n === 1 ? "" : "s"}`;

/** Each spec's text laid out in its box, in order, or why the copy could not be measured. */
export function measured(k: LineKit, specs: readonly SpSpec[]): BodyLayout[] | string {
  const d = drawnWith(k.w, k.slide, specs.map((s) => spXml(k.x, s)).join(""), () => undefined);
  if (typeof d === "string") return d;
  const first = d.slide.pieces.length - specs.length;
  const out: BodyLayout[] = [];
  for (const [j, s] of specs.entries()) {
    const path = [first + j];
    const body = pieceAt(d.slide.pieces, path)?.text;
    if (body == null) return "a new shape is not in the copy";
    const l = layoutBody(body, s.box, d.deck, d.slide, { piece: path }, k.w.ctx.fonts);
    if (l.status === "not_computed") return l.why ?? "its text could not be measured";
    out.push(l);
  }
  return out;
}

/** The least height a laid-out text fits in, by its fit's band. */
export const fitted = (l: BodyLayout): number => Math.ceil(l.needs / fitShare(l.metrics)) + SLACK;

const paraHeight = (l: BodyLayout, i: number): number =>
  (l.spacing[i]?.[0] ?? 0) + sum(l.heights[i] ?? []) + (l.spacing[i]?.[1] ?? 0);

export interface Rooms {
  /** Each card's paragraphs' new space after in hundredths of a point; null where a paragraph keeps its own. */
  readonly after: readonly (readonly (number | null)[])[];
  /** The tallest card's text height with those spaces. */
  readonly text: number;
  /** The texts given room for more lines than some card's needs. */
  readonly widened: readonly { readonly i: number; readonly lines: number }[];
}

/**
 * Text i of every card given the height of the tallest text i. With `level`, only a text i that costs no blank line
 * (every card's text i has as many lines) or that `level(i)` names is given it: composed cards keep a figure level, and
 * set a heading's text right under it when a neighbour's heading wraps.
 */
export function rooms(ls: readonly BodyLayout[], level?: (i: number) => boolean): Rooms {
  const n = Math.max(...ls.map((l) => l.lines.length));
  const counts = (i: number): number[] =>
    ls.flatMap((l) => (i < l.lines.length ? [l.lines[i] ?? 0] : []));
  const shared = Array.from(
    { length: n },
    (_, i) => level === undefined || level(i) || new Set(counts(i)).size <= 1,
  );
  const tallest = Array.from({ length: n }, (_, i) =>
    Math.max(...ls.map((l) => (i < l.lines.length ? paraHeight(l, i) : 0))),
  );
  const after = ls.map((l) =>
    l.lines.map((_, i) => {
      const extra = (tallest[i] ?? 0) - paraHeight(l, i);
      return extra < EMU_PER_SPC || shared[i] !== true
        ? null
        : Math.round(((l.spacing[i]?.[1] ?? 0) + extra) / EMU_PER_SPC);
    }),
  );
  const heights = ls.map((l, j) =>
    sum(
      l.lines.map((_, i) => {
        const a = after[j]?.[i] ?? null;
        const own = paraHeight(l, i);
        return a === null ? own : own - (l.spacing[i]?.[1] ?? 0) + a * EMU_PER_SPC;
      }),
    ),
  );
  const widened = tallest.flatMap((_, i) => {
    const c = counts(i).filter((x) => x > 0);
    const most = Math.max(...c);
    return shared[i] === true && c.some((x) => x < most) ? [{ i, lines: most }] : [];
  });
  return { after, text: Math.max(...heights), widened };
}

interface CardSize {
  readonly h: number;
  /** The bottom inset: the padding less the fit's band, so the padding drawn stays even. */
  readonly b: number;
  readonly why: "needs" | "sent" | "area";
}

/** `corner`: the text rectangle's inset on each side, which core/fit counts in the height a card's text needs. */
function cardSize(
  text: number,
  pad: number,
  corner: number,
  share: number,
  asked: Emu | null,
  slot: number,
): CardSize {
  const framed = text + pad + 2 * corner;
  const natural = Math.max(text + 2 * (pad + corner), Math.ceil(framed / share) + SLACK);
  const h = asked ?? Math.min(natural, slot);
  const b = Math.max(0, Math.min(pad, Math.floor(h * share) - SLACK - framed));
  return { h, b, why: asked !== null ? "sent" : natural > slot ? "area" : "needs" };
}

function cardsSaid(r: Rooms, size: CardSize, pad: number): string {
  const widened = r.widened.map((x) => `text ${x.i + 1} has room for ${lines(x.lines)}`);
  const level =
    widened.length === 0
      ? "each text starts level across the cards"
      : `${widened.join(" and ")} in every card, so each text starts level across the cards`;
  const why = size.why === "sent" ? ", as sent" : size.why === "area" ? ", all the area has" : "";
  return `  lined up: ${level}; each card ${inches(size.h)} in tall${why}, ${inches(pad)} in padding, text from the top`;
}

const specOf = (items: readonly Item[], j: number): SpSpec | null => items[j]?.sp ?? null;

/**
 * The inset of the cards' text rectangle on each side, at most: adj is written whole, so the inset core/fit reads from
 * it can pass CORNER by half a unit of adj at the card's shorter side, which is at most `tallest`.
 */
const cornerOf = (specs: readonly { readonly s: SpSpec }[], tallest: number): number =>
  specs.some(({ s }) => s.prst === "roundRect")
    ? Math.ceil(CORNER + ((0.5 * tallest) / 100_000) * (1 - Math.SQRT1_2))
    : 0;

/** A card written again at its box, from its top, with its paragraphs' space after and its corner. */
function card(
  s: SpSpec,
  box: Box,
  pad: number,
  size: CardSize,
  after: readonly (number | null)[],
): SpSpec {
  const paras = s.paras.map((q, i) => {
    const a = after[i] ?? null;
    return a === null ? q : { ...q, after: a };
  });
  const adj = s.prst === "roundRect" ? adjOf(box) : undefined;
  const insets = { l: pad, t: pad, r: pad, b: size.b };
  return { ...s, anchor: "t", box, paras, insets, ...(adj === undefined ? {} : { adj }) };
}

/**
 * The cards (items at `cards`, laid out by `place` at a height) on shared lines, as tall as their text needs or
 * `asked`; or why their text could not be measured. A card with no text takes the others' box.
 */
export function lineUpCards(
  k: LineKit,
  items: readonly Item[],
  cards: readonly number[],
  place: (h: number) => readonly Box[],
  asked: Emu | null,
): Lined | string {
  const specs = cards.flatMap((j) => {
    const s = specOf(items, j);
    return s === null ? [] : [{ j, s }];
  });
  const pad = Math.min(PAD, Math.round(Math.min(...specs.map(({ s }) => s.box.w)) / 10));
  const texted = specs.filter(({ s }) => s.paras.length > 0);
  // Measured with the insets and the corner each card is written with: core/fit adds the text rectangle itself.
  const top = texted.map(({ s }) => ({
    ...s,
    anchor: "t" as const,
    insets: { l: pad, t: pad, r: pad, b: pad },
    ...(s.prst === "roundRect" ? { adj: adjOf(s.box) } : {}),
  }));
  if (top.length === 0) return "no card holds text";
  const ls = measured(k, top);
  if (typeof ls === "string") return ls;
  const r = rooms(ls);
  const share = Math.min(...ls.map((l) => fitShare(l.metrics)));
  const slot = top[0]?.box.h ?? 0;
  const corner = cornerOf(specs, Math.max(slot, asked ?? 0));
  const size = cardSize(r.text, pad, corner, share, asked, slot);
  const boxes = place(size.h);
  const out = [...items];
  for (const { j, s } of specs) {
    const box = boxes[j];
    const item = items[j];
    if (box === undefined || item === undefined) continue;
    const c = texted.findIndex((t) => t.j === j);
    const sp = card(s, box, pad, size, r.after[c] ?? []);
    out[j] = { ...item, xml: spXml(k.x, sp), box, sp };
  }
  return { items: out, said: cardsSaid(r, size, pad) };
}

/**
 * A timeline's texts above the line (items at `above`) and below it (`below`), each set the height of its tallest,
 * from the top, and never past the box it had; or why their text could not be measured.
 */
export function lineUpSteps(
  k: LineKit,
  items: readonly Item[],
  above: readonly number[],
  below: readonly number[],
): Lined | string {
  const at = [...above, ...below];
  const specs = at.flatMap((j) => {
    const sp = items[j]?.sp;
    return sp === undefined ? [] : [{ ...sp, anchor: "t" as const }];
  });
  if (specs.length === 0) return "no step holds text";
  const ls = measured(k, specs);
  if (typeof ls === "string") return ls;
  const out = [...items];
  const most: number[] = [];
  for (const [from, idx, up] of [
    [0, above, true],
    [above.length, below, false],
  ] as const) {
    const own = ls.slice(from, from + idx.length);
    if (own.length === 0) continue;
    const h = Math.max(...own.map(fitted));
    most.push(Math.max(...own.map((l) => sum(l.lines))));
    for (const [c, j] of idx.entries()) {
      const s = specs[from + c];
      const item = items[j];
      if (s === undefined || item === undefined) continue;
      const tall = Math.min(h, s.box.h);
      const box = { ...s.box, y: (up ? s.box.y + s.box.h - tall : s.box.y) as Emu, h: tall as Emu };
      const sp: SpSpec = { ...s, box };
      out[j] = { ...item, xml: spXml(k.x, sp), box, sp };
    }
  }
  const [a, b] = most;
  const said =
    b === undefined || below.length === 0
      ? `the texts above the line each have room for ${lines(a ?? 0)}`
      : `the texts above the line each have room for ${lines(a ?? 0)} and those below it for ${lines(b)}`;
  return { items: out, said: `  lined up: ${said}, from the top` };
}
