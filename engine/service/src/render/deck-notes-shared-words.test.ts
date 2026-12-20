// Words a slide draws in two places, a key's "Done" that a table's cell also holds, are measured for the key where they
// are drawn in its box, not at the first place the drawing holds them: the key drawn whole inside its box is noted
// for nothing. The drawn lines are laid out by hand.
import { expect, test } from "vitest";
import type { DeckPiece } from "./deck-types.ts";
import { deckNotes } from "./deck-notes.ts";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { normal } from "./pages.ts";
import { place } from "./place.ts";

const drawn = (text: string, x0: number, x1: number, top: number, order: number): DrawnLine => {
  const n = normal(text).length;
  return {
    text,
    rect: { x0, top, x1, bottom: top + 12 },
    base: top + 9,
    order,
    size: 10,
    xs: Float32Array.from(
      Array.from({ length: n }, (_, k) => [x0 + ((x1 - x0) * k) / n, x0 + ((x1 - x0) * (k + 1)) / n]).flat(),
    ),
  };
};

test("measures a key's words where its box draws them, not in a table cell above holding the same words", () => {
  // The table's cells, drawn first, its last column holding the key's words; then the key, drawn in its box.
  const lines = [
    drawn("Span State", 420, 700, 120, 0),
    drawn("14 Done", 420, 700, 140, 1),
    drawn("22 Late", 420, 700, 160, 2),
    drawn("Done", 72, 104, 440, 3),
    drawn("Late", 260, 290, 440, 4),
  ];
  const key = (anchor: string, text: string, x0: number): DeckPiece => ({
    anchor,
    text,
    box: { x0, top: 434, x1: x0 + 158, bottom: 466 },
    fit: "fits",
    grows: false,
    footer: false,
  });
  const pieces = [key("k0001", "Done", 58), key("k0002", "Late", 245)];
  // A slide no taller than its pieces need, so its lower part is not empty.
  const page: DrawnPage = { page: 1, w: 960, h: 480, lines, objects: [], cut: [] };
  const slide = { anchor: "s0001", number: 1, hidden: false, pieces, anchors: ["k0001", "k0002"] };
  const notes = deckNotes([{ page, slide, lines, placed: place([lines], pieces) }]);
  expect(notes.filter((n) => n.kind === "text_outside_box")).toEqual([]);
});
