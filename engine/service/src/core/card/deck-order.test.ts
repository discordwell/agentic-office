// What moved among a deck's paragraphs: found in one pass over the deck's units, however many boxes they stand in.
import type { AnchorId } from "@agentic-office/types";
import { expect, it } from "vitest";
import type { Unit } from "../deck-write/units.ts";
import { movedParagraphs } from "./deck-order.ts";

/** A map that counts how often it is gone through. */
class Counted extends Map<AnchorId, Unit | null> {
  passes = 0;
  override [Symbol.iterator](): MapIterator<[AnchorId, Unit | null]> {
    this.passes++;
    return super[Symbol.iterator]();
  }
  override entries(): MapIterator<[AnchorId, Unit | null]> {
    this.passes++;
    return super.entries();
  }
}

/** Boxes of three paragraphs each, those of box `turned` in another order. */
function units(boxes: number, turned: number | null): Counted {
  const out = new Counted();
  for (let b = 0; b < boxes; b++)
    for (let k = 0; k < 3; k++) {
      const paragraph = b === turned ? (k + 1) % 3 : k;
      out.set(`b${b}p${k}` as AnchorId, { kind: "paragraph", body: { holder: `b${b}` }, slide: { key: 256 }, paragraph } as unknown as Unit);
    }
  return out;
}

it("names the paragraph that passed the others in its box, going through the units no more often for more boxes", () => {
  const passes = [2, 60].map((boxes) => {
    const [was, now] = [units(boxes, null), units(boxes, 1)];
    expect([...movedParagraphs(was, now)]).toEqual(["b1p2"]);
    return was.passes + now.passes;
  });
  expect(passes[1]).toBe(passes[0]);
});
