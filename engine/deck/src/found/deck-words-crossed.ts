// Words with a line or an arrow drawn through them, across the middle of their letters: not one that passes over or
// under them, that a filled piece hides there, or that ends at them, as an arrow does that points to words. A line joined
// to a piece at each end is looked at with the way round it (core/connect/crossings.ts).
import { bodyWords, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { joinedOn, stoodOf, type Joined, type Point } from "@agentic-office/service/core/connect";
import { packagePart } from "@agentic-office/service/core";
import { comeByClicks } from "@agentic-office/service/core/pml";
import type { Box } from "@agentic-office/types";
import { slideFit, type Placed } from "../drawn.ts";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { quoted, slidesOf, type Spot } from "@agentic-office/service/ao/found";

/** The part of a line's height its letters fill, from its top; and how much of its ends is left out, 0.05 in. */
const LETTERS = { from: 0.35, to: 0.72 };
const ENDS = 45_720;
/** Points along a stretch of a line are looked at this far apart, 0.02 in. */
const STEP = 18_288;
/** An end nearer the words than this, 0.1 in, points to them. */
const POINTS = 91_440;

/** Words turned by a camera of their own are drawn elsewhere than their box says. */
export const TILTED: RegExp = /<a:camera\b[^>]*>\s*<a:rot\b/u;

/** The gap left between a line that is moved and the words it goes over or under, 0.04 in, and how far it is sent at the most. */
const GAP = 36_576;
const FURTHEST = 457_200;
const EMU = 914_400;

interface Crossed extends Spot {
  readonly words: string;
  readonly arrow: boolean;
  /** The shortest way for the line that takes it through no words; null where there is none so near, or it goes aslant. */
  readonly way: string | null;
}

export const within = (b: Box, [x, y]: Point, by = 0): boolean => x >= b.x - by && x <= b.x + b.w + by && y >= b.y - by && y <= b.y + b.h + by;
/** The middle of the letters of a line of words. */
export const middle = (l: Box): Box => ({ ...l, x: (l.x + ENDS) as Box["x"], w: Math.max(0, l.w - 2 * ENDS) as Box["w"], y: (l.y + l.h * LETTERS.from) as Box["y"], h: (l.h * (LETTERS.to - LETTERS.from)) as Box["h"] });

/** Points along a path. */
export function pointsOf(path: readonly Point[]): Point[] {
  return path.slice(1).flatMap(([x, y], i) => {
    const [x0, y0] = path[i] ?? [x, y];
    const n = Math.max(1, Math.ceil(Math.hypot(x - x0, y - y0) / STEP));
    return Array.from({ length: n + 1 }, (_, k): Point => [x0 + ((x - x0) * k) / n, y0 + ((y - y0) * k) / n]);
  });
}

/** The pieces whose words a line is drawn through. */
function through(all: readonly Placed[], line: Joined, at: number): Placed[] {
  const points = pointsOf(line.path);
  const ends = [points[0], points.at(-1)].flatMap((p) => (p === undefined ? [] : [p]));
  /** Whether a filled piece in front of the line covers it there. */
  const hidden = (p: Point): boolean => all.slice(at + 1).some(([m, , e]) => e?.opaque === true && m.kind !== "group" && within(e.box, p));
  return all.filter(([p, , e]) => {
    if (e === undefined || p.kind === "group" || e.turned || e.words.length === 0) return false;
    if (ends.some((x) => e.words.some((l) => within(l, x, POINTS)) || (e.opaque && within(e.box, x)))) return false;
    return e.words.some((l) => points.some((x) => within(middle(l), x) && !hidden(x)));
  });
}

/** The shortest way for a line that goes straight across or down, joined to nothing, over or under all the words along it. */
function wayOff(all: readonly Placed[], line: Joined, slide: { readonly cx: number; readonly cy: number }): string | null {
  const [a, b, ...bends] = line.path;
  if (a === undefined || b === undefined || bends.length > 0 || line.start !== null || line.end !== null || all.find(([p]) => p === line.c.piece)?.[1].length !== 1) return null;
  const across = a[1] === b[1];
  if (!across && a[0] !== b[0]) return null;
  const [along, off] = across ? [0, 1] : [1, 0];
  const [from, to, at] = [Math.min(a[along] ?? 0, b[along] ?? 0), Math.max(a[along] ?? 0, b[along] ?? 0), a[off] ?? 0];
  const spans = all
    .flatMap(([p, , e]) => (p.kind === "group" ? [] : (e?.words ?? [])))
    .map((w) => (across ? { s: w.x, e: w.x + w.w, lo: w.y, hi: w.y + w.h } : { s: w.y, e: w.y + w.h, lo: w.x, hi: w.x + w.w }))
    .filter((w) => w.s < to && w.e > from);
  const free = (x: number): boolean => x > 0 && x < (across ? slide.cy : slide.cx) && Math.abs(x - at) <= FURTHEST && spans.every((w) => x <= w.lo - GAP + 1 || x >= w.hi + GAP - 1);
  const [best] = spans.flatMap((w) => [w.lo - GAP, w.hi + GAP]).filter(free).toSorted((x, y) => Math.abs(x - at) - Math.abs(y - at));
  if (best === undefined) return null;
  const side = across ? (best < at ? "up" : "down") : best < at ? "left" : "right";
  return `${side} ${(Math.abs(best - at) / EMU).toFixed(2)} in, to ${(best / EMU).toFixed(2)} in from the slide's ${across ? "top" : "left edge"}, where it runs through no words`;
}

function crossedIn({ doc, deck }: DeckRead): Crossed[] {
  return deck.slides.flatMap((s, i): Crossed[] => {
    if (s.hidden || !s.pieces.some((p) => p.kind === "connector" || p.children.length > 0)) return [];
    const lines = joinedOn(stoodOf(s.pieces)).filter((l) => l.start === null || l.end === null);
    const all = lines.length === 0 ? [] : (slideFit(deck, i)?.all ?? []);
    if (all.length === 0 || comeByClicks(doc, s)) return [];
    const xml = packagePart(doc, s.part)?.xml?.text ?? "";
    return lines.flatMap((line) => {
      const { piece } = line.c;
      if (piece.hidden || /<a:ln\b[^>]*>\s*<a:noFill\b/u.test(xml.slice(piece.src.from, piece.src.to))) return [];
      const heads = piece.connector?.heads;
      const way = wayOff(all, line, deck.size);
      return through(all, line, all.findIndex(([p]) => p === piece)).filter(([p]) => !TILTED.test(xml.slice(p.src.from, p.src.to))).map(([p]) => ({ slide: i + 1, key: `crossed ${bodyWords(p.text)}`, words: bodyWords(p.text), arrow: heads?.start === true || heads?.end === true, way }));
    });
  });
}

export function wordsCrossed({ was, now }: DeckLook): Finding[] {
  const found = crossedIn(now);
  const had = new Set(was === null || found.length === 0 ? [] : crossedIn(was).map((x) => x.key));
  const anew = found.filter((x) => !had.has(x.key));
  const [first] = anew;
  if (first === undefined) return [];
  const what = anew.every((x) => x.arrow) ? "arrow" : "line";
  const words = [...new Set(anew.map((x) => quoted(x.words)))];
  const ways = new Set(anew.map((x) => x.way));
  return [
    {
      ...{ key: first.key, at: slidesOf(anew), rank: 1 },
      seen: words.length === 1 ? `${what === "arrow" ? "an" : "a"} ${what} runs through the words ${words[0] ?? ""}` : `${what}s run through the words ${some(words)}`,
      fix: ways.size === 1 && first.way !== null ? `Move the ${what} ${first.way}` : `Move the ${what}${words.length === 1 ? "" : "s"} or the words`,
    },
  ];
}
