// A deck's anchors across a batch: each unit that no operation takes out keeps its anchor wherever it lands, and what
// goes is retired with all under it.
import type { AnchorId, AnchorMap, DeckAnchorEntry, DraftRev, OpId, SlideKey } from "@agentic-office/types";
import { expect, it } from "vitest";
import { AnchorMapMismatch } from "./bind.ts";
import { inheritDeckAnchors, type DeckAnchorEdits } from "./deck-inherit.ts";

const [ONE, TWO] = [256 as SlideKey, 257 as SlideKey];
const e = (slide: SlideKey, anchor: string, kind: DeckAnchorEntry["kind"], ...path: number[]): DeckAnchorEntry => ({ format: "pptx", anchor: anchor as AnchorId, kind, slide, path });
/** Two slides: a body of two bulleted paragraphs and a caption with notes under it, and a body of one. */
const MAP: AnchorMap<DeckAnchorEntry> = {
  entries: [
    e(ONE, "s", "slide"),
    e(ONE, "b", "piece", 0),
    e(ONE, "g", "bullet_group", 0, 0),
    e(ONE, "p0", "paragraph", 0, 0),
    e(ONE, "p1", "paragraph", 0, 1),
    e(ONE, "c", "piece", 1),
    e(ONE, "q0", "paragraph", 1, 0),
    e(ONE, "n", "notes", -1),
    e(TWO, "t", "slide"),
    e(TWO, "d", "piece", 0),
    e(TWO, "r0", "paragraph", 0, 0),
  ],
  retired: [],
};
const op = 1 as OpId;
const id = (x: string): AnchorId => x as AnchorId;
const inherited = (edits: Partial<DeckAnchorEdits>) => inheritDeckAnchors(MAP, { moved: [], made: [], slides: [], removed: [], ...edits }, 1 as DraftRev);
const WAS = ["b 0", "p0 0.0", "g 0.0", "p1 0.1", "c 1", "q0 1.0", "n -1", "d 0", "r0 0.0"];
const swapped = (...pairs: readonly (readonly [string, ...string[]])[]): string[] => WAS.flatMap((x) => pairs.find(([was]) => was === x)?.slice(1) ?? [x]).toSorted();

const CASES: readonly (readonly [string, Partial<DeckAnchorEdits>, string[], string[]])[] = [
  ["a paragraph on the other slide", { moved: [{ op, anchor: id("p1"), to: { after: id("r0") } }] }, swapped(["p1 0.1", "p1 0.1"]), []],
  ["a piece before another", { moved: [{ op, anchor: id("c"), to: { before: id("b") } }] }, swapped(["b 0", "b 1"], ["p0 0.0", "p0 1.0"], ["g 0.0", "g 1.0"], ["p1 0.1", "p1 1.1"], ["c 1", "c 0"], ["q0 1.0", "q0 0.0"]), []],
  ["a new paragraph between two", { made: [{ op, anchor: id("m"), kind: "paragraph", to: { after: id("p0") } }] }, swapped(["p1 0.1", "m 0.1", "p1 0.2"]), []],
  ["a new slide", { slides: [{ op, entries: [e(258 as SlideKey, "u", "slide"), e(258 as SlideKey, "x", "piece", 0)] }] }, swapped(["r0 0.0", "r0 0.0", "x 0"]), []],
  ["a piece taken out", { removed: [{ op, anchor: id("b") }] }, swapped(["b 0"], ["p0 0.0"], ["g 0.0"], ["p1 0.1"], ["c 1", "c 0"], ["q0 1.0", "q0 0.0"]), ["b", "g", "p0", "p1"]],
  ["a slide taken out", { removed: [{ op, anchor: id("t") }] }, swapped(["d 0"], ["r0 0.0"]), ["d", "r0", "t"]],
  ["the paragraph that a group of bullets rides on taken out", { removed: [{ op, anchor: id("p0") }] }, swapped(["p0 0.0"], ["p1 0.1", "p1 0.0"]), ["p0"]],
];
it("the others keep their anchors wherever they land, and what goes is retired with all under it", () => {
  const after = CASES.map(([name, edits]) => {
    const out = inherited(edits);
    return [name, out.entries.filter((x) => x.kind !== "slide").map((x) => `${x.anchor} ${x.path.join(".")}`).toSorted(), out.retired.map((x) => x.anchor).toSorted()];
  });
  expect(after).toEqual(CASES.map(([name, , now, gone]) => [name, now, gone]));
});

it("a batch that names an anchor the map lacks is a core fault", () => {
  expect(() => inherited({ moved: [{ op, anchor: id("zz"), to: { after: id("p0") } }] })).toThrow(AnchorMapMismatch);
});
