// New cards laid out as the old deck's, measured: each part in its place in its card, a text that needs more height
// pushing down what stands under it in every card of its row, a figure kept on one line, and what stood between two of
// the old cards, an arrow, between each two of the new.
import type { Box, NewShape, ShapeWords } from "@agentic-office/types";
import { fitShare, layoutBody, type BodyLayout } from "../../fit/index.ts";
import { around, bottom, IN, right } from "../../forms/seen.ts";
import { resolveIcon } from "../../icons/index.ts";
import { layoutOf, pieceAt } from "../../pml/index.ts";
import { drawnWith } from "../table/measure.ts";
import { partXml, type Leaf } from "./parts.ts";
import { cellAt, closedUp, gridFor, joinAt, moved, partsIn, pushed, type Grid } from "./place.ts";
import { boxIn, frameLine, toned } from "./mark.ts";
import { counting, wordsOf } from "./slots.ts";
import type { Card, Ctx, Taken } from "./taken.ts";

/** A part of a new card: the deck's own part it is drawn as, its words or null, its size against the deck's, its box. */
export interface Drawn {
  readonly leaf: Leaf;
  readonly words: readonly ShapeWords[] | null;
  readonly scale: number;
  readonly box: Box;
  /** The icon drawn in its place, by its Lucide name; null for the part itself. */
  readonly icon: string | null;
  /** The outline in place of its own, on the box of a card that stands out by its tone. */
  readonly line?: string;
}
export interface DrawnCards {
  readonly parts: readonly Drawn[];
  /** The box each new card draws, a band over it too, in their order; null for one that draws none. */
  readonly boxes: readonly (Box | null)[];
}

/** How far down the cards may reach: to the slide's foot, or to what stands under them. */
function floorOf(c: Ctx): number {
  const { deck } = c.w.state;
  const slide = c.at.slide.slide;
  const feet = (layoutOf(deck, slide)?.placeholders ?? []).flatMap((p) => (p.box !== null && ["ftr", "sldNum", "dt"].includes(p.type) ? [p.box.y] : []));
  const under = slide.pieces.filter((p) => p !== c.at.placeholder?.piece && p.box.y >= bottom(c.at.box) - 0.05 * IN && p.box.x < right(c.at.box) && c.at.box.x < right(p.box)).map((p) => p.box.y);
  return Math.min(deck.size.cy - 0.3 * IN, ...feet, ...under) - 0.08 * IN;
}

/** One text of the new cards: the card's place, its part's place in it, and the words at the box the part has there. */
interface Ask {
  readonly i: number;
  readonly l: number;
  readonly leaf: Leaf;
  readonly box: Box;
  readonly words: readonly ShapeWords[];
}
/** The sizes a figure is tried at, so it stands on one line; those under LINE only for words a circle has to hold. */
const FIGURES: readonly number[] = [1, 0.85, 0.72, 0.6, 0.5, 0.42];
const LINE = 0.6;
/** A face measured by another's widths may be this much wider. */
const UNSURE = 0.82;

export const cardOf = (t: Taken, i: number): Card => t.drawn[i] as Card;

function asksOf(c: Ctx, t: Taken, laid: readonly (readonly Box[])[]): Ask[] {
  const count = new Map(t.slots.filter((s) => s.role === "count").map((s) => [s.k, counting(t.cards.map((x) => x.leaves[s.k]?.said ?? ""))] as const));
  const wordsAt = (i: number, k: number): readonly ShapeWords[] | undefined => {
    const number = count.get(k);
    return number == null ? t.said[i]?.get(k) : [{ text: wordsOf(c.op.shapes[i] as NewShape).number ?? number(i) }];
  };
  return laid.flatMap((boxes, i) =>
    boxes.flatMap((box, l) => {
      const leaf = cardOf(t, i).leaves[l] as Leaf;
      const words = leaf.words ? wordsAt(i, l) : undefined;
      return words === undefined ? [] : [{ i, l, leaf, box, words }];
    }),
  );
}

interface Measured {
  /** The height each text needs, by its card and part. */
  readonly needs: readonly ReadonlyMap<number, number>[];
  /** A figure takes more than one line. */
  readonly broken: boolean;
  /** Words need more height than the circle they stand in, which grown would be one no more. */
  readonly burst: boolean;
}

function measured(c: Ctx, t: Taken, asks: readonly Ask[], scaleOf: (l: number) => number): Measured | null {
  const slide = c.at.slide.slide;
  const xml = asks.map((a, k) => partXml(a.leaf, { id: 90_000 + k, box: a.box, words: a.words, lang: c.lang, scale: scaleOf(a.l) }));
  const d = drawnWith(c.w, slide, xml.join(""), () => undefined);
  if (typeof d === "string") return null;
  const first = d.slide.pieces.length - asks.length;
  const role = new Map(t.slots.map((s) => [s.k, s.role] as const));
  const needs = t.said.map(() => new Map<number, number>());
  let [broken, burst] = [false, false];
  for (const [k, a] of asks.entries()) {
    const path = [first + k];
    const body = pieceAt(d.slide.pieces, path)?.text;
    if (body == null) return null;
    const at = (w: number): BodyLayout => layoutBody(body, { ...a.box, w: Math.round(w) } as Box, d.deck, d.slide, { piece: path }, c.w.ctx.fonts);
    const sure = at(a.box.w);
    const l = sure.metrics === "approximate" ? at(a.box.w * UNSURE) : sure;
    if (l.status === "not_computed") return null;
    if (role.get(a.l) === "count") continue;
    const need = Math.ceil(l.needs / fitShare(l.metrics)) + 2;
    needs[a.i]?.set(a.l, need);
    if (a.leaf.round && need > a.box.h) burst = true;
    if (role.get(a.l) === "stat" && l.needs > at(20 * IN).needs * 1.3) broken = true;
  }
  return { needs, broken, burst };
}

/** What stands between the cards of one row, or between a card and the one under it. */
function joinsIn(t: Taken, grid: Grid, y: number, row: readonly number[], h: number): Drawn[] {
  return t.joins.length === 0 ? [] : row.slice(0, t.units.way === "column" ? 1 : -1).flatMap((i) => {
    if (t.units.way === "column" && i === t.said.length - 1) return [];
    const j = t.joins[Math.min(i, t.joins.length - 1)] as Taken["joins"][number];
    return [{ leaf: j.leaf, words: j.leaf.words ? [{ text: j.leaf.said }] : null, scale: 1, icon: null, box: joinAt(j, t.units, grid, cellAt(grid, i).x, y, h) }];
  });
}

/** The cards, `across` side by side, their texts at `scale` of the deck's size: their parts, or null where they do not fit. */
export function drawnAt(c: Ctx, t: Taken, across: number, scale: number): DrawnCards | null {
  const n = t.said.length;
  const floor = floorOf(c);
  const grid = gridFor(t.units, c.at.box, n, across, floor - c.at.box.y);
  const icons = c.op.shapes.map((x) => (x.slots?.icon == null ? null : (resolveIcon(x.slots.icon)?.name ?? null)));
  const laid = Array.from({ length: n }, (_, i) => {
    const { leaves, box } = cardOf(t, i);
    const boxes = partsIn(leaves, box, grid.w, grid.h);
    return icons.some((x) => x !== null) ? boxes : closedUp(leaves, boxes);
  });
  const asks = asksOf(c, t, laid);
  const stats = new Set(t.slots.filter((s) => s.role === "stat").map((s) => s.k));
  let m: Measured | null = null;
  let scaleOf = (_: number): number => scale;
  for (const figure of stats.size === 0 ? [1] : FIGURES) {
    if (figure < LINE && m?.burst !== true) break;
    scaleOf = (l) => (stats.has(l) ? scale * figure : scale);
    m = measured(c, t, asks, scaleOf);
    if (m === null || (!m.broken && !m.burst)) break;
  }
  if (m === null || m.burst) return null;
  const out: Drawn[] = [];
  const cards: (Box | null)[] = [];
  const framed = t.dims ? new Set<number>() : toned(c.op);
  let y = grid.y;
  for (let r = 0; r < grid.down; r++) {
    const row = Array.from({ length: Math.min(across, n - r * across) }, (_, i) => r * across + i);
    // Cards of one row share their lines: each part's height is that of the fullest card's.
    const shared = new Map<number, number>();
    for (const i of row) for (const [l, h] of m.needs[i] ?? []) shared.set(l, Math.max(shared.get(l) ?? 0, h));
    let tallest = grid.h;
    for (const i of row) {
      const { leaves } = cardOf(t, i);
      const boxes = pushed(leaves, laid[i] ?? [], shared, grid.h);
      tallest = Math.max(tallest, ...boxes.map((b) => bottom(b)));
      const { x } = cellAt(grid, i);
      const b = boxIn(cardOf(t, i));
      cards[i] = b < 0 ? null : moved(around(boxes.filter((_, l) => leaves[l]?.filled === true)), x, y);
      leaves.forEach((leaf, l) => {
        const words = asks.find((a) => a.i === i && a.l === l)?.words ?? null;
        const icon = leaf.picture ? (icons[i] ?? null) : null;
        // A picture in a card is of the old subject, and a text with no words shows nothing.
        if ((leaf.picture && icon === null) || (words === null && leaf.words && !leaf.filled)) return;
        const line = l === b && framed.has(i) ? { line: frameLine(c, cardOf(t, i)) } : {};
        out.push({ leaf, words, scale: scaleOf(l), icon, box: moved(boxes[l] as Box, x, y), ...line });
      });
    }
    out.push(...joinsIn(t, grid, y, row, tallest));
    y += tallest + grid.gapY;
  }
  return y - grid.gapY > floor + 0.02 * IN ? null : { parts: out, boxes: cards };
}
