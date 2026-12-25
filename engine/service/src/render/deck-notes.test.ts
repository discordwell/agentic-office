// Where the drawing and core/fit's measure disagree: a box measured to fit whose text is drawn past it is noted; one
// measured to overflow whose whole text is drawn inside it is not, as the page shows no fault. Words a slide draws in two
// places are measured for a piece where its own box draws them. The drawn lines are laid out by hand here.
import { describe, expect, test } from "vitest";
import type { DeckPiece } from "./deck-types.ts";
import { deckNotes } from "./deck-notes.ts";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { normal } from "./pages.ts";
import { place } from "./place.ts";

/** Each character of the text at an equal share of x0 to x1, as DrawnLine's xs holds it. */
const spread = (text: string, x0: number, x1: number): number[] => {
  const n = normal(text).length;
  return Array.from({ length: n }, (_, k) => [
    x0 + ((x1 - x0) * k) / n,
    x0 + ((x1 - x0) * (k + 1)) / n,
  ]).flat();
};

const line = (text: string, top: number, order: number, x0 = 72, x1 = 300): DrawnLine => ({
  text,
  rect: { x0, top, x1, bottom: top + 14 },
  base: top + 11,
  order,
  size: 14,
  xs: Float32Array.from(spread(text, x0, x1)),
});

function slideWith(
  piece: Omit<DeckPiece, "anchor" | "text" | "grows" | "footer">,
  tops: readonly number[],
) {
  const lines = tops.map((t, i) => line(`The box's words, line ${i + 1}`, t, i));
  const page: DrawnPage = { page: 1, w: 960, h: 540, lines, objects: [], cut: [] };
  const p: DeckPiece = {
    ...piece,
    anchor: "b0x01",
    text: lines.map((l) => l.text).join(" "),
    grows: false,
    footer: false,
  };
  const slide = { anchor: "s0001", number: 1, hidden: false, pieces: [p], anchors: ["b0x01"] };
  return deckNotes([{ page, slide, lines, placed: place([lines], [p]) }]);
}

const BOX = { x0: 60, top: 60, x1: 400, bottom: 120 };

describe("the drawing against core/fit", () => {
  test("a box measured to overflow, its whole text drawn inside, prints no note: the page shows no fault", () => {
    expect(slideWith({ box: BOX, fit: "overflows" }, [64, 80, 96])).toEqual([]);
  });

  test("a box measured to fit, its text drawn past it, says so with the length", () => {
    const [note] = slideWith({ box: BOX, fit: "fits" }, [64, 80, 96, 112, 128]);
    expect(note?.kind).toBe("text_outside_box");
    expect(note?.text).toMatch(
      /below its box as drawn; the measurement said it fits, so the two disagree; a larger box takes it whole$/u,
    );
  });

  test("a box is named by its first words beside its anchor", () => {
    const [note] = slideWith({ box: BOX, fit: "fits" }, [64, 80, 96, 112, 128]);
    expect(note?.text).toMatch(/^slide 1: the text of "The box's words, line 1 The box's words…" \{[^{}]+\} runs /u);
  });

  test("a measure the drawing bears out says nothing of a disagreement", () => {
    expect(slideWith({ box: BOX, fit: "fits" }, [64, 80, 96])).toEqual([]);
  });
});

describe("lines at the slide's upper and lower edge, 540 pt down", () => {
  const cut = (tops: readonly number[]): string[] =>
    slideWith({ box: { x0: 60, top: -20, x1: 400, bottom: 560 }, fit: "fits" }, tops).map((n) => n.text);

  test("one that an edge cuts is told of", () => {
    expect(cut([400, 531])).toEqual(["slide 1: text runs off the slide's lower edge, where it is cut off"]);
    expect(cut([-8, 400])).toEqual(["slide 1: text runs off the slide's upper edge, where it is cut off"]);
  });

  test("one that only touches it is not, nor one that lies off the slide altogether", () => {
    expect(cut([-1, 400, 527])).toEqual([]);
    expect(cut([-16, 400, 545])).toEqual([]);
  });
});

describe("two pieces whose words the converter draws on one line", () => {
  // Side by side on one baseline, the reader joins their words into one line from x 72 to 690.
  const piece = (anchor: string, text: string, x0: number, x1: number): DeckPiece => ({
    anchor,
    text,
    box: { x0, top: 60, x1, bottom: 120 },
    fit: "fits",
    grows: false,
    footer: false,
  });
  const left = piece("l0001", "Words of the left box", 60, 300);
  const right = piece("r0001", "Words of the right box, drawn level", 400, 700);
  const joined: DrawnLine = {
    text: `${left.text} ${right.text}`,
    rect: { x0: 72, top: 64, x1: 690, bottom: 78 },
    base: 75,
    order: 0,
    size: 14,
    xs: Float32Array.from([...spread(left.text, 72, 280), ...spread(right.text, 410, 690)]),
  };
  // A slide no taller than its pieces need, so its lower part is not empty.
  const page: DrawnPage = { page: 1, w: 960, h: 140, lines: [joined], objects: [], cut: [] };
  const slide = {
    anchor: "s0001",
    number: 1,
    hidden: false,
    pieces: [left, right],
    anchors: ["l0001", "r0001"],
  };

  test("takes each piece's text as its own words, each inside its box: no note", () => {
    const placed = place([[joined]], [left, right]);
    expect(deckNotes([{ page, slide, lines: [joined], placed }])).toEqual([]);
  });
});

test("measures a key's words where its box draws them, not in a table cell above holding the same words", () => {
  // The table's cells, drawn first, its last column holding the key's words; then the key, drawn in its box.
  const lines = [
    line("Span State", 120, 0, 420, 700),
    line("14 Done", 140, 1, 420, 700),
    line("22 Late", 160, 2, 420, 700),
    line("Done", 440, 3, 72, 104),
    line("Late", 440, 4, 260, 290),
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

describe("labels whose last line the drawing gives before their first", () => {
  const label = (anchor: string, text: string, x0: number, top: number): DeckPiece => ({
    anchor,
    text,
    box: { x0, top, x1: x0 + 120, bottom: top + 60 },
    fit: "fits",
    grows: false,
    footer: false,
  });
  const notes = (lines: readonly DrawnLine[], pieces: readonly DeckPiece[]) => {
    // A slide no taller than its pieces need, so its lower part is not empty.
    const page: DrawnPage = { page: 1, w: 960, h: 170, lines, objects: [], cut: [] };
    const anchors = pieces.map((p) => p.anchor);
    const slide = { anchor: "s0001", number: 1, hidden: false, pieces, anchors };
    return deckNotes([{ page, slide, lines, placed: place([lines], pieces) }]);
  };

  test("side by side: the first letters of the next label are not the last line of the one before", () => {
    const pieces = [
      label("l0001", "Fence down May 2031 Done", 20, 60),
      label("l0002", "Garden wall Jun 2031 Late", 160, 60),
      label("l0003", "Lamps and wires tested Jul 2031 Done", 300, 60),
    ];
    const row: DrawnLine = {
      ...line("Done Late Done", 96, 2, 65, 375),
      xs: Float32Array.from([
        ...spread("Done", 65, 95),
        ...spread("Late", 210, 230),
        ...spread("Done", 345, 375),
      ]),
    };
    const lines = [
      line("Fence down", 64, 0, 50, 110),
      line("May 2031", 80, 1, 55, 105),
      row,
      line("Garden wall", 64, 3, 185, 255),
      line("Jun 2031", 80, 4, 195, 245),
      line("Lamps and wires tested", 64, 5, 304, 416),
      line("Jul 2031", 80, 6, 335, 385),
    ];
    expect(notes(lines, pieces)).toEqual([]);
  });

  test("one under the other: nor are they where the next label stands below", () => {
    const pieces = [
      label("l0001", "Garden wall Jun 2031 Late", 160, 20),
      label("l0002", "Lamps and wires tested Jul 2031", 160, 120),
    ];
    const lines = [
      line("Late", 56, 0, 210, 230),
      line("Garden wall", 24, 1, 185, 255),
      line("Jun 2031", 40, 2, 195, 245),
      line("Lamps and wires tested", 124, 3, 164, 276),
      line("Jul 2031", 140, 4, 195, 245),
    ];
    expect(notes(lines, pieces)).toEqual([]);
  });
});
