// The room a form's places take. A slide's text box is often as tall as its words, or as wide; a place takes the room
// that is free: a text runs down to what stands under it and a title or line of text across to what stands beside it, so
// new words that are longer have where to go.
import type { Box } from "@agentic-office/types";
import { paragraphText } from "../pieces/members.ts";
import type { DeckModel } from "../pml/index.ts";
import { effectiveBody, effectivePara } from "../pml/index.ts";
import type { Read } from "./read.ts";
import { bottom, holds, IN, isFigure, isFilled, meets, near, right, type Seen } from "./seen.ts";

const GAP = 0.1 * IN;

/** The top of what the slide draws along its bottom edge, or a bottom margin. */
const bandOf = (deck: DeckModel, r: Read): number =>
  Math.min(deck.size.cy - 0.25 * IN, ...r.kept.filter((k) => k.look === null && k.box.y > deck.size.cy * 0.8).map((k) => k.box.y - GAP));

/** Where a footer or a number goes on a slide that shows neither: over what the slide draws along its bottom edge. */
export function footPlaces(deck: DeckModel, r: Read): { readonly ftr: Box; readonly sldNum: Box } {
  const h = 0.3 * IN;
  const x = r.title?.box.x ?? 0.6 * IN;
  const y = bandOf(deck, r) - h;
  const w = 0.9 * IN;
  return { ftr: { x, y, w: deck.size.cx * 0.6, h } as Box, sldNum: { x: deck.size.cx - x - w, y, w, h } as Box };
}

/** Where the slide's content ends: over its footer, or over the room of the one a new slide may take. */
function floorOf(deck: DeckModel, r: Read): number {
  const feet = Object.values(r.foot).map((s) => s.box.y);
  return feet.length > 0 ? Math.min(bandOf(deck, r), ...feet) : footPlaces(deck, r).ftr.y - GAP / 2;
}

/** The lines the words take in their box, near enough. */
function linesOf(s: Seen, width: number): number {
  const pt = s.look?.sizePt ?? 18;
  const row = Math.max(1, width / ((s.look?.bold === true ? 0.56 : 0.5) * pt * 12_700));
  return Math.max(1, (s.piece.text?.paragraphs ?? []).reduce((n, p) => n + Math.ceil(paragraphText(p).length / row), 0));
}

/**
 * A title that stands alone, as a cover's, with room for one line more: downwards where that is free, else upwards from
 * where its words end, so a longer title does not run over what stands under it.
 */
export function titleRoom(deck: DeckModel, r: Read, s: Seen, b: Box): { readonly box: Box; readonly anchor?: "b" } {
  const body = effectiveBody(deck, s.slide, s.piece);
  const line = (s.look?.sizePt ?? 18) * 1.2 * 12_700;
  const insets = (body.insets.l ?? 0) + (body.insets.r ?? 0);
  const words = linesOf(s, s.box.w - insets) * line;
  const [top, foot] = [body.insets.t ?? 0, body.insets.b ?? 0];
  const start = body.anchor === "b" ? bottom(b) - foot - words : body.anchor === "ctr" ? b.y + (b.h - words) / 2 : b.y + top;
  const end = start + words;
  const across = [r.subtitle, ...r.texts, ...r.kept].filter((o): o is Seen => o !== null && o !== s && !holds(o.box, s.box, 0.1) && o.box.x < right(b) && b.x < right(o.box));
  const under = Math.min(deck.size.cy, ...across.filter((o) => o.box.y >= end - line / 2).map((o) => o.box.y));
  if (under - end >= line * 0.9) return { box: body.anchor === "t" || body.anchor === null ? ({ ...b, h: Math.max(b.h, end + line + foot - b.y) } as Box) : b };
  const panel = r.kept.filter((k) => holds(k.box, s.box, 0.1)).map((k) => k.box.y + GAP);
  const over = Math.max(0.3 * IN, ...panel, ...across.filter((o) => bottom(o.box) <= start + line / 2).map((o) => bottom(o.box)));
  const y = Math.max(over, start - line - top);
  return start - y < line * 0.7 ? { box: b } : { box: { ...b, y, h: end + foot - y } as Box, anchor: "b" };
}

export interface Room {
  boxOf(s: Seen, kind: "title" | "line" | "text" | "frame"): Box;
}

export function roomOn(deck: DeckModel, r: Read): Room {
  const units = r.units === null ? [] : r.units.units.flat();
  const pieces = [...units, ...r.texts, ...r.tables, ...r.charts, ...r.pictures, ...r.kept, ...[r.title, r.subtitle].filter((s): s is Seen => s !== null)];
  const floor = floorOf(deck, r);
  const lefts = [r.title, ...r.texts].flatMap((s) => (s === null ? [] : [s.box.x]));
  const margin = Math.min(...lefts, 0.6 * IN);
  /** What stands in the way of `s`: not what it lies in, nor what lies behind it already. */
  const others = (s: Seen): Box[] =>
    pieces.filter((p) => p !== s && !holds(p.box, s.box, 0.1) && !meets(p.box, s.box)).map((p) => p.box);
  const panel = (s: Seen): Box | undefined => r.kept.map((k) => k.box).filter((b) => holds(b, s.box, 0.1) && b.w < deck.size.cx * 0.97).sort((a, b) => a.w * a.h - b.w * b.h)[0];
  return {
    boxOf(s, kind) {
      const b = s.box;
      if (kind === "frame") return b;
      const body = effectiveBody(deck, s.slide, s.piece);
      const align = effectivePara(deck, s.slide, { piece: [s.at] }, 0).align;
      const inside = panel(s);
      const wall = Math.min(deck.size.cx - margin, inside === undefined ? Infinity : right(inside) - GAP);
      const beside = others(s).filter((o) => o.x >= right(b) - GAP && o.y < bottom(b) && b.y < bottom(o));
      const reach = Math.min(wall, ...beside.map((o) => o.x - GAP));
      const own = isFilled(s);
      const grows = !own && !isFigure(s) && align === "l" && (kind !== "text" || body.wrap === "none") && reach > right(b);
      const w = grows ? reach - b.x : b.w;
      const under = others(s).filter((o) => o.y >= bottom(b) - GAP && o.x < b.x + w && b.x < right(o));
      const base = Math.min(floor, inside === undefined ? Infinity : bottom(inside) - GAP, ...under.map((o) => o.y - GAP));
      // A title whose box runs down over what stands under it, its words above that, ends where that starts.
      const over = kind === "title" ? [...units, ...r.texts, ...r.tables, ...r.charts].map((o) => o.box).filter((o) => o.y > b.y + 0.35 * IN && o.y < bottom(b) && o.x < right(b) && b.x < right(o)) : [];
      if (over.length > 0) return { x: b.x, y: b.y, w, h: Math.min(...over.map((o) => o.y)) - b.y } as Box;
      const tall = kind === "text" && !own && (body.anchor ?? "t") === "t" && base > bottom(b);
      // A list beside a picture or a table ends where that ends, near enough.
      const level = r.pictures.concat(r.tables, r.charts).map((o) => bottom(o.box)).find((y) => near(y, base, 0.4) && y <= base);
      return { x: b.x, y: b.y, w, h: tall ? (level ?? base) - b.y : b.h } as Box;
    },
  };
}
