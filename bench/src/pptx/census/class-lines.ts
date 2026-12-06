// The census's class lines: each class, place class and shape class as one line, so a write that changes a deck's
// habits (a master's title size, five slides' bullet colour) changes the census even where no one slide line would.
import type { DeckRead } from "../reader/index.ts";
import { deckClasses } from "./classes.ts";
import { placeClasses, shapeClasses } from "./places.ts";

export function classLines(deck: DeckRead): [string, unknown][] {
  const box = (b: { x: number; y: number; w: number; h: number } | null): unknown =>
    b === null ? null : [b.x, b.y, b.w, b.h].map(Math.round);
  return [
    ...deckClasses(deck).map((c): [string, unknown] => [
      `class/${c.id}`,
      { look: c.look, source: c.source, slides: c.slides },
    ]),
    ...placeClasses(deck).map((p): [string, unknown] => [
      `place/${p.layout}/${p.placeholder}`,
      { box: box(p.box), source: p.source, slides: p.slides },
    ]),
    ...shapeClasses(deck).map((s): [string, unknown] => [
      `shape/${s.name}`,
      { look: s.look, slides: s.slides },
    ]),
  ];
}
