// Where new cards of the deck's own kind stand: in the room its cards had, as many side by side as were asked, their gap
// kept, so fewer cards are wider and more are narrower; each part keeps its place in its card, one as wide as the card
// growing with it. A text that needs more height pushes down what stands under it, in every card of the row alike.
import type { Box, Emu } from "@agentic-office/types";
import type { Units } from "../../forms/index.ts";
import { around, bottom, IN, near, right } from "../../forms/seen.ts";
import type { Leaf } from "./parts.ts";
import type { Join } from "./taken.ts";

export interface Grid {
  readonly across: number;
  readonly down: number;
  readonly w: number;
  readonly h: number;
  readonly gapX: number;
  readonly gapY: number;
  readonly x: number;
  readonly y: number;
}

const at = (x: number, y: number, w: number, h: number): Box => ({ x: Math.round(x), y: Math.round(y), w: Math.max(1, Math.round(w)), h: Math.max(1, Math.round(h)) }) as Box;

/** The room between two cards side by side, and between two one under the other. */
function gaps(boxes: readonly Box[], across: number): { readonly x: number; readonly y: number } {
  const [a, b, under] = [boxes[0], boxes[1], boxes[across]];
  const x = a === undefined || b === undefined || across < 2 ? 0 : b.x - right(a);
  const y = a === undefined || under === undefined ? Math.max(x, 0.15 * IN) : under.y - bottom(a);
  return { x, y };
}

/** `n` cards on `area`, `across` side by side, each as tall as the deck's own unless their rows need more room. */
export function gridFor(u: Units, area: Box, n: number, across: number, room: number): Grid {
  const boxes = u.units.map((x) => around(x.map((s) => s.box)));
  const gap = gaps(boxes, u.across);
  const down = Math.ceil(n / across);
  const [w0, h0] = [Math.max(...boxes.map((b) => b.w)), Math.max(...boxes.map((b) => b.h))];
  const gapX = across > u.across && gap.x > 0.3 * w0 ? gap.x * (u.across / across) : gap.x;
  const share = (area.w - gapX * (across - 1)) / across;
  const w = u.way === "column" || across === u.across ? Math.min(w0, share) : share;
  const gapY = u.way === "column" ? gap.y : Math.min(gap.y, 0.4 * IN);
  const most = (room - gapY * (down - 1)) / down;
  // A list closer than the deck's keeps a little between its lines.
  if (h0 > most && u.way === "column") return { across, down, w, h: h0, gapX, gapY: Math.max(0.04 * IN, (room - h0 * down) / Math.max(1, down - 1)), x: area.x, y: area.y };
  return { across, down, w, h: Math.min(h0, most), gapX, gapY, x: area.x, y: area.y };
}

export const cellAt = (g: Grid, i: number): Box => at(g.x + (i % g.across) * (g.w + g.gapX), g.y + Math.floor(i / g.across) * (g.h + g.gapY), g.w, g.h);

/** A part's box across a card as wide as `w`: stretched with it, or kept at the side or the middle it stood on. */
function acrossCard(b: Box, card: Box, w: number): { readonly x: number; readonly w: number } {
  const more = w - card.w;
  const left = b.x - card.x;
  if (b.w >= card.w * 0.55) return { x: left, w: b.w + more };
  if (near(b.x + b.w / 2, card.x + card.w / 2)) return { x: left + more / 2, w: b.w };
  const end = right(card) - right(b);
  return end < left && end < card.w * 0.25 ? { x: left + more, w: b.w } : { x: left, w: b.w };
}

/** Each part's box in a card of `w` by `h` at 0, 0, before any text pushes another. */
export function partsIn(leaves: readonly Leaf[], card: Box, w: number, h: number): Box[] {
  const less = Math.min(0, h - card.h);
  const boxes = leaves.map((l) => {
    const x = acrossCard(l.box, card, w);
    const y = l.box.y - card.y;
    const tall = l.box.h >= card.h * 0.6;
    const low = !tall && y > card.h * 0.5 && bottom(card) - bottom(l.box) < y ? less : 0;
    return at(x.x, y + low, x.w, tall ? l.box.h + less : l.box.h);
  });
  return leaves.reduce((out, l, k) => (l.round ? kept(out, k) : out), boxes);
}

/** The boxes with the circle at `k` a circle still, on the middle of its room, and what stands under it moved up to it. */
function kept(boxes: readonly Box[], k: number): Box[] {
  const c = boxes[k] as Box;
  const d = Math.min(c.w, c.h);
  return boxes.map((b, i) => (i === k ? at(c.x + (c.w - d) / 2, c.y, d, d) : b.y >= bottom(c) - 0.05 * IN ? at(b.x, b.y - (c.h - d), b.w, b.h) : b));
}

/** The boxes with the room of a card's icon given to what stands under it, for cards that have none. */
export function closedUp(leaves: readonly Leaf[], boxes: readonly Box[]): Box[] {
  const k = leaves.findIndex((l) => l.picture);
  const icon = boxes[k];
  if (icon === undefined) return [...boxes];
  const under = boxes.filter((b, i) => i !== k && b.y >= bottom(icon) - 0.05 * IN);
  const up = Math.min(...under.map((b) => b.y)) - icon.y;
  return boxes.map((b) => (under.includes(b) ? at(b.x, b.y - up, b.w, b.h) : b));
}

/** The room a text has down to what stands under it in its card, or to the card's end. */
function roomUnder(boxes: readonly Box[], leaves: readonly Leaf[], k: number, h: number): number {
  const b = boxes[k] as Box;
  if (leaves[k]?.filled === true) return b.h;
  const under = boxes.filter((o, i) => i !== k && leaves[i]?.words === true && o.y > b.y + 0.1 * IN && o.x < right(b) && b.x < right(o)).map((o) => o.y);
  const boxed = leaves.some((l, i) => !l.words && l.filled && (boxes[i]?.h ?? 0) >= h * 0.6);
  return Math.min(...under, boxed ? h - 0.08 * IN : Math.max(h, bottom(b))) - b.y;
}

/** The boxes with each text given the height it needs: what stands under a taller one moves down, and the card grows. */
export function pushed(leaves: readonly Leaf[], boxes: readonly Box[], needs: ReadonlyMap<number, number>, h: number): Box[] {
  // Texts side by side, as a name and what it stands for, are one line: each is as tall as the taller.
  const needOf = (k: number): number =>
    Math.max(...[...needs].flatMap(([o, need]) => (near(boxes[o]?.y ?? 0, boxes[k]?.y ?? 0, 0.05) && near(boxes[o]?.h ?? 0, boxes[k]?.h ?? 0, 0.05) ? [need] : [])));
  const order = [...needs.keys()].sort((a, b) => (boxes[a]?.y ?? 0) - (boxes[b]?.y ?? 0));
  const shift = boxes.map(() => 0);
  const heights = boxes.map((b) => b.h as number);
  let grown = 0;
  for (const k of order) {
    const b = boxes[k] as Box;
    const need = needOf(k);
    const room = roomUnder(boxes, leaves, k, h);
    const over = Math.max(0, need - room);
    heights[k] = Math.max(Math.min(b.h, room), need);
    if (over === 0) continue;
    boxes.forEach((o, i) => {
      if (i !== k && o.y > b.y + 0.1 * IN) shift[i] = (shift[i] ?? 0) + over;
    });
    grown += over;
  }
  return boxes.map((b, i) => {
    const tall = !leaves[i]?.words && b.h >= h * 0.6;
    return at(b.x, b.y + (tall ? 0 : (shift[i] ?? 0)), b.w, tall ? b.h + grown : (heights[i] ?? b.h));
  });
}

/** Where what joins two cards stands after the card at `x`, `y`: as far into the room between them as it stood. */
export function joinAt(j: Join, u: Units, g: Grid, x: number, y: number, h: number): Box {
  const boxes = u.units.map((c) => around(c.map((s) => s.box)));
  const [was, next] = [boxes[j.after] as Box, boxes[j.after + 1] as Box];
  const b = j.leaf.box;
  if (u.way === "column") return at(x + b.x - was.x, y + h + (b.y - bottom(was)) + (g.gapY - (next.y - bottom(was))) / 2, b.w, b.h);
  return at(x + g.w + (b.x - right(was)) + (g.gapX - (next.x - right(was))) / 2, y + b.y - was.y, b.w, b.h);
}

export const moved = (b: Box, x: Emu | number, y: Emu | number): Box => at(b.x + x, b.y + y, b.w, b.h);
