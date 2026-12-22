// A slide's drawing of its subject: boxes with a word or two, arrows from one to the next, callouts on a picture. Its
// labels are no places a new slide's words could go to, and its shapes say nothing without them, so a kind of slide with
// one has the room it stood in as one place.
import type { Box } from "@agentic-office/types";
import type { DeckModel } from "../pml/index.ts";
import { around, bottom, IN, isFigure, right, type Seen } from "./seen.ts";
import type { Units } from "./units.ts";

export interface Drawing {
  readonly box: Box;
  /** The place of its first piece among the slide's. */
  readonly at: number;
}

const LABEL = 0.08;
const MANY = 6;
const area = (b: Box): number => Math.max(0, b.w) * Math.max(0, b.h);
const shared = (a: Box, b: Box): number =>
  area({ x: 0, y: 0, w: Math.min(right(a), right(b)) - Math.max(a.x, b.x), h: Math.min(bottom(a), bottom(b)) - Math.max(a.y, b.y) } as Box);

/** Whether its words have less room than eleven letters of theirs take side by side, or than an inch. */
const narrow = (s: Seen): boolean => !isFigure(s) && s.box.w / 12_700 < Math.max(72, 5.5 * (s.look?.sizePt ?? 0));

const isLabel = (deck: DeckModel, s: Seen): boolean =>
  s.look !== null && s.piece.placeholder === null && area(s.box) < LABEL * deck.size.cx * deck.size.cy;

/** A slide's units, but for those that are boxes of a diagram: others stand beside them, and arrows that join none of the units. */
export function withoutDiagram(deck: DeckModel, units: Units | null, own: readonly Seen[]): Units | null {
  if (units === null) return null;
  const its = new Set([...units.units.flat(), ...units.joins]);
  const beside = own.filter((s) => !its.has(s));
  return beside.some((s) => s.points && s.look === null) && beside.filter((s) => isLabel(deck, s)).length > 1 ? null : units;
}

/** The texts of the slide that label its drawing, or none: there are three or more, and they crowd or point. */
export function labelsOf(deck: DeckModel, texts: readonly Seen[], all: readonly Seen[]): readonly Seen[] {
  const labels = texts.filter((s) => isLabel(deck, s));
  if (labels.length < 3) return [];
  const crossed = labels.some((a, i) => labels.slice(i + 1).some((b) => shared(a.box, b.box) > 0.2 * Math.min(area(a.box), area(b.box))));
  const shown = all.filter((s) => s.piece.picture !== null).length;
  return labels.filter(narrow).length > 1 || crossed || (labels.length > MANY && shown < 2) || all.some((s) => s.points) ? labels : [];
}

/** The room of the drawing its labels and shapes make, as wide as the title where nothing else stands beside it. */
export function drawingOf(deck: DeckModel, title: Seen | null, pieces: readonly Seen[], others: readonly Seen[]): Drawing | null {
  if (pieces.length === 0) return null;
  const b = around(pieces.map((s) => s.box));
  const alone = others.length === 0 && title !== null;
  const left = Math.max(0.3 * IN, alone ? Math.min(b.x, title.box.x) : b.x);
  const end = Math.min(deck.size.cx - 0.3 * IN, alone ? Math.max(right(b), right(title.box)) : right(b));
  const top = Math.max(0.3 * IN, b.y, title !== null && title.box.y < b.y ? Math.min(bottom(title.box), b.y + b.h / 3) : 0);
  const foot = Math.min(deck.size.cy - 0.6 * IN, bottom(b));
  return { box: { x: left, y: top, w: end - left, h: foot - top } as Box, at: Math.min(...pieces.map((s) => s.at)) };
}
