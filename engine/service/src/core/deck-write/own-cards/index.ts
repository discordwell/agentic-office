// New cards drawn as the deck draws its own (add_shapes). In a deck made in another's look, the old deck's cards, figures,
// steps or numbered lines give the drawing: their shapes, colours, corners and type, any number of them, in the room
// they had. The set taken is the one that stood where the new cards go, else the nearest one whose parts hold the new
// cards' lines. A badge stands on its card's top edge, and a tone that sets a card apart is a frame round it (mark.ts),
// or dims the others where the deck does that (lit.ts). A call that asks what no card of the deck has, a bar or a join,
// is composed as any (compose/).
import type { AddShapes, Box, NewShape } from "@agentic-office/types";
import { iconGeometry, iconStroke, resolveIcon } from "../../icons/index.ts";
import type { Placed } from "../content-area.ts";
import type { Item } from "../shapes/told.ts";
import { spXml, type Px } from "../shapes/xml.ts";
import type { DeckWork } from "../work.ts";
import { cardOf, drawnAt, type DrawnCards } from "./draw.ts";
import { badgeOn, boxIn, toned } from "./mark.ts";
import { partXml } from "./parts.ts";
import { takenFrom, type Ctx, type Taken } from "./taken.ts";

/** The one plain set of cards the call asks, or null where it asks more than cards of words. */
function asked(op: AddShapes): { readonly shapes: readonly NewShape[]; readonly columns: number | null; readonly down: boolean } | null {
  const row = op.rows?.[0];
  const part = row?.parts[0];
  if (op.rows?.length !== 1 || row?.parts.length !== 1 || part === undefined) return null;
  if (row.title !== null || part.title !== null || part.table !== null || part.chart !== null || part.join !== null) return null;
  const plain = op.shapes.every((s) => {
    const x = s.slots;
    return x !== null && x.chip === null && x.bar === null && s.fill === null && (x.icon === null || resolveIcon(x.icon) !== null);
  });
  if (!plain || op.shapes.length === 0) return null;
  return { shapes: op.shapes, columns: part.arrange === "grid" ? part.columns : null, down: part.arrange === "column" };
}

/** The sizes the words are tried at, against the deck's. */
const TRIES: readonly number[] = [1, 0.92, 0.85, 0.78];
/** The least size the words of a card go down to, unless the deck's own are smaller. */
const LEAST = 12;

/** How many cards stand side by side, the way asked and the deck's own first. */
function waysOf(t: Taken, columns: number | null): number[] {
  const n = t.said.length;
  const { way, across } = t.units;
  if (way === "column") return [1];
  if (columns !== null) return [Math.min(n, columns)];
  if (way === "grid") return [across, across + 1, across + 2, n].map((k) => Math.min(k, n));
  return n > across ? [n, Math.ceil(n / 2)] : [n];
}

export interface OwnCards {
  readonly items: readonly Item[];
  readonly lined: string;
}

/** The call's cards drawn as the deck's own, or null where it has none like them or they do not fit so. */
export function ownCards(w: DeckWork, op: AddShapes, at: Placed, x: Px): OwnCards | null {
  const like = w.ctx.like?.() ?? null;
  const want = like === null ? null : asked(op);
  if (like === null || want === null) return null;
  const c: Ctx = { w, op, at, lang: x.lang };
  const badged = want.shapes.some((s) => s.slots?.badge != null);
  const timeline = op.rows?.[0]?.parts[0]?.arrange === "timeline";
  const t = takenFrom(c, like, want.shapes, timeline);
  if (t === null || (badged && t.cards.some((x) => boxIn(x) < 0))) return null;
  const least = Math.min(...t.cards.flatMap((x) => x.leaves.flatMap((l) => (l.words ? [l.sizePt] : []))));
  for (const scale of TRIES) {
    if (scale < 1 && least * scale < Math.min(LEAST, least)) break;
    for (const across of new Set(waysOf(t, want.columns))) {
      const d = drawnAt(c, t, across, scale);
      if (d !== null) return written(c, x, t, d, scale);
    }
  }
  return null;
}

/** An icon in the place of the deck's own, drawn by its line in the colour of the deck's. */
function iconXml(x: Px, id: number, name: string, box: Box): string {
  const size = Math.min(box.w, box.h);
  const inner = { x: Math.round(box.x + (box.w - size) / 2), y: Math.round(box.y + (box.h - size) / 2), w: size, h: size } as Box;
  const geom = iconGeometry(x.a, name) ?? undefined;
  return spXml(x, { id, name: `Icon ${id - 1}`, prst: "rect", box: inner, fill: "none", line: { ref: "accent1" }, paras: [], anchor: "ctr", textBox: false, lineW: iconStroke(size), descr: `${name} icon`, ...(geom === undefined ? {} : { geom }) });
}

function written(c: Ctx, x: Px, t: Taken, { parts: drawn, boxes }: DrawnCards, scale: number): OwnCards | null {
  const part = c.at.slide.slide.part;
  const items = drawn.map(({ leaf, words, scale: by, box, icon, line }): Item => {
    const id = c.w.shapeIds.next(part, c.w.plan.tokens(part));
    if (icon !== null) return { xml: iconXml(x, id, icon, box), box, label: `icon "${icon}"`, texts: [], id };
    return { xml: partXml(leaf, { id, box, words, lang: c.lang, scale: by, ...(line === undefined ? {} : { line }) }), box, label: leaf.label, texts: (words ?? []).map((q) => q.text), id };
  });
  const badges = boxes.map((b, i) => (b === null ? [] : badgeOn(c, x, i, cardOf(t, i), b, t.units.way === "column")));
  if (!badges.every((b): b is Item[] => b !== null)) return null;
  const framed = toned(c.op).size === 0 ? "" : t.dims ? "; those without the tone are dimmed, as its own are" : boxes.includes(null) ? "; the deck's own have no box, so no tone is drawn" : "; its tone is a frame round a card";
  const iconless = c.op.shapes.some((s) => s.slots?.icon != null) && !drawn.some((d) => d.icon !== null) ? "; the deck's own have no icon, so none is drawn" : "";
  const size = scale === 1 ? "" : `, their words at ${Math.round(scale * 100)}% of its size`;
  return { items: [...items, ...badges.flat()], lined: `  drawn as the cards of the deck it is like${size}${framed}${iconless}` };
}
