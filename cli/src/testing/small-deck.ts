// A small deck for one test: its slides' pieces as the generator writes them, in one theme, with a title and text
// boxes in one line each.
import { writePptx, type GDeck, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";

const THEME = {
  name: "Office",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};

export const smallDeck = (
  title: string,
  slides: readonly GSlide[],
  media: GDeck["media"] = [],
  charts: GDeck["charts"] = [],
  sections: NonNullable<GDeck["sections"]> = [],
): Uint8Array => writePptx({ title, theme: THEME, sectionTitleSize: 40, charts, media, slides, sections });

/** The slide's title, its run with `look`. */
export const titleOf = (text: string, look: Omit<GRun, "text"> = {}): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text, ...look }] }] },
});

