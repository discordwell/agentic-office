// A small deck for one test: its slides' pieces as the generator writes them, in one theme, with a title and text
// boxes in one line each.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { box, writePptx, type GDeck, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";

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

/** The slide's content placeholder, a paragraph a line. */
export const contentOf = (lines: readonly string[], look: Omit<GRun, "text"> = {}): GPiece => ({
  kind: "shape",
  name: "Content 2",
  ph: { type: "body", idx: 1 },
  body: { paras: lines.map((text) => ({ runs: [{ text, ...look }] })) },
});

/** A text box of one line, 7 in wide, at x 1 and `y`. */
export const boxOf = (name: string, y: number, text: string, look: Omit<GRun, "text"> = {}): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(1, y, 7, 0.6),
  body: { paras: [{ runs: [{ text, ...look }] }] },
});

/** A part of a deck's file, `/ppt/slides/slide2.xml`, as its XML; "" where it has none. */
export function deckPart(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, name);
  return read?.ok === true ? read.xml.text : "";
}
