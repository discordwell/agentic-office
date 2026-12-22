// A deck whose look is drawn on its slides by hand, all on the blank layout of a theme nobody set: a cover, points, a
// row of three cards, a table and a last slide like the cover, in Arial, wine and brass, with the maker's mark in the
// corner of the slides between and a footer typed into a text box on each.
import { box, writePptx, type GBox, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";

export const WINE = "7A2E3A";
export const BRASS = "C9A24B";
export const LINEN = "F4EEE6";
const INK = "2B2326";
/** The footer's own colour, too pale to read on white. */
export const PALE = "C4BEBA";

/** Words the old deck shows, none of which a deck in its look may hold. */
export const LOOM_WORDS = ["Loom seven", "Warp tension", "Selvedge", "Reed marks", "Bobbins", "Wefting shed"] as const;

const fill = (name: string, b: GBox, rgb: string): GPiece => ({ kind: "shape", name, box: b, fill: { rgb } });
const words = (name: string, b: GBox, lines: readonly string[], look: Omit<GRun, "text">, bullet = false): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: b,
  body: { paras: lines.map((text) => ({ runs: [{ text, font: "Arial", ...look }], ...(bullet ? { bullet: { char: "•" } } : {}) })) },
});
const rgb = (hex: string): { readonly color: { readonly rgb: string } } => ({ color: { rgb: hex } });

const cover = (title: string, sub: string): GSlide => ({
  layout: "Blank",
  pieces: [
    fill("Back", box(0, 0, 13.333, 7.5), WINE),
    fill("Rule", box(0.9, 4.1, 2, 0.06), BRASS),
    words("Head", box(0.9, 2.2, 10, 1.6), [title], { size: 44, bold: true, ...rgb("FFFFFF") }),
    words("Under", box(0.9, 4.4, 10, 0.7), [sub], { size: 20, ...rgb(LINEN) }),
  ],
});

const inside = (title: string, n: number, pieces: readonly GPiece[]): GSlide => ({
  layout: "Blank",
  pieces: [
    fill("Band", box(0, 0, 13.333, 1), WINE),
    words("Head", box(0.7, 0.2, 10, 0.6), [title], { size: 26, bold: true, ...rgb("FFFFFF") }),
    { kind: "picture", name: "Mark", alt: "Ring on a wine square", box: box(12.2, 0.2, 0.6, 0.6), media: 0 },
    ...pieces,
    words("Foot", box(0.7, 6.95, 5, 0.35), ["Wefting shed"], { size: 10, ...rgb(PALE) }),
    words("Page", box(12, 6.95, 0.7, 0.35), [String(n)], { size: 10, ...rgb(PALE) }),
  ],
});

/** Where the first and the last card of the row stand, in inches: its left and its right edge. */
export const ROW = { left: 0.7, right: 12.7, y: 1.6, h: 3 } as const;

const card = (i: number, head: string, text: string, numbered: boolean): GPiece[] => {
  const x = ROW.left + i * 4.1;
  return [
    fill(`Card ${i + 1}`, box(x, ROW.y, 3.8, ROW.h), LINEN),
    fill(`Edge ${i + 1}`, box(x, ROW.y, 3.8, 0.08), BRASS),
    words(`Card head ${i + 1}`, box(x + 0.2, 1.85, 3.4, 0.5), [head], { size: 18, bold: true, ...rgb(BRASS) }),
    words(`Card text ${i + 1}`, box(x + 0.2, 2.45, 3.4, 1.8), [text], { size: 14, ...rgb(INK) }),
    ...(numbered ? [words(`Card number ${i + 1}`, box(x + 3, 4.1, 0.6, 0.4), ["I".repeat(i + 1)], { size: 12, ...rgb(BRASS) })] : []),
  ];
};

/** `numbered`: each card of its row also shows its number, I to III, in the corner. */
export function drawnDeck({ numbered = false }: { readonly numbered?: boolean } = {}): Uint8Array {
  return writePptx({
    title: "Loom seven",
    theme: {
      name: "Office",
      colors: {
        ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
        ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47" },
        ...{ hlink: "0563C1", folHlink: "954F72" },
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    charts: [],
    media: [{ w: 60, h: 60, bands: [WINE], disc: BRASS }],
    slides: [
      cover("Loom seven runs again", "Bobbins and belts"),
      inside("Warp tension by shift", 2, [
        words("Points", box(0.7, 1.6, 11.5, 4), ["Selvedge held on both sides", "Reed marks gone by noon", "Belts last a season"], { size: 20, ...rgb(INK) }, true),
      ]),
      inside("What the fitters changed", 3, [
        ...card(0, "Bobbins", "Wound on one side, so the thread runs off without a snatch.", numbered),
        ...card(1, "Reed marks", "Filed flat and oiled at the start of every shift.", numbered),
        ...card(2, "Selvedge", "Two threads doubled at each edge of the cloth.", numbered),
      ]),
      inside("Metres by shift", 4, [
        { kind: "table", name: "Table", box: box(0.7, 1.6, 11.5, 2), rows: [["Shift", "Metres"], ["Early", "412"], ["Late", "388"]] },
      ]),
      cover("Loom seven stays", "Ask the Wefting shed"),
    ],
  });
}
