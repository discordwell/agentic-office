// A new text box that names its size takes the look of the deck's words nearest that size: a caption typed under a big
// figure is plain text, not the figure's bold centred accent, a source note looks like the deck's other notes, and a
// new figure like its figures. Words over twice the size, or under half of it, are no guide, and a colour of the light
// slides that cannot be read on a dark one is not taken there.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectivePara, effectiveRun, readDeck } from "@agentic-office/service/core/pml";
import { box, writePptx, type GPara, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "1C1C1C",
    lt1: "FFFFFF",
    dk2: "23404A",
    lt2: "EEEEEE",
    accent1: "2B6F5E",
    accent2: "C46A1B",
    accent3: "777777",
    accent4: "5A4B8A",
    accent5: "A33B3B",
    accent6: "3B7DA3",
    hlink: "0563C1",
    folHlink: "954F72",
  },
  major: "Cambria",
  minor: "Calibri",
} as const;

const textBox = (y: number, h: number, para: GPara): GPiece => ({
  kind: "shape",
  name: "TextBox",
  textBox: true,
  box: box(0.9, y, 11.5, h),
  body: { paras: [para] },
});

const words = (text: string, run: Omit<GRun, "text">, align?: "ctr" | "r"): GPara => ({
  runs: [{ ...run, text }],
  ...(align === undefined ? {} : { align }),
});

const figure = (text: string): GPiece =>
  textBox(1.9, 2.4, words(text, { size: 110, bold: true, color: { slot: "accent1" } }, "ctr"));

const slide = (head: string, ...pieces: readonly GPiece[]): GSlide => ({
  layout: "Title Only",
  pieces: [
    {
      kind: "shape",
      name: "Title 1",
      ph: { type: "title", idx: 0 },
      body: { paras: [{ runs: [{ text: head }] }] },
    },
    ...pieces,
  ],
});

/** A deck of `slides`, opened, a line added to its first slide and saved: how the words of that line are drawn. */
async function drawn(slides: readonly GSlide[], line: string): Promise<Record<string, unknown>> {
  const file = written(
    "Heronry.pptx",
    writePptx({ title: "Heronry", theme: THEME, sectionTitleSize: 40, slides, charts: [], media: [] }),
  );
  await ao("open", file);
  pieceAdded(file, 1, line);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = readDeck(opened.doc);
  const first = read.ok ? read.model.slides[0] : undefined;
  if (!read.ok || first === undefined) throw new Error("the deck does not read");
  const at = { piece: [first.pieces.length - 1] };
  const run = effectiveRun(read.model, first, at, 0, 0);
  return {
    pt: run.sizePt,
    bold: run.bold,
    colour: run.color.ref ?? run.color.rgb,
    rgb: run.color.rgb,
    side: effectivePara(read.model, first, at, 0).align,
  };
}

const FIGURES = [
  slide("Nests counted", figure("418")),
  slide("Nests lost", figure("17")),
  slide("Nests a tree", figure("6 to 4")),
  slide("Trees climbed", figure("61%")),
];

it("writes a caption under a deck's big figures as plain text", async () => {
  expect(await drawn(FIGURES, "text box · x 0.90 y 5.20 w 11.50 h 0.70 · text 24 pt: nests held a brood by May")).toEqual({
    pt: 24,
    bold: false,
    colour: "tx1",
    rgb: "1C1C1C",
    side: "l",
  });
});

it("writes a new big figure in the figures' look", async () => {
  const bare = [slide("Broods raised"), ...FIGURES];
  expect(await drawn(bare, "text box · x 0.90 y 1.90 w 11.50 h 2.20 · text 96 pt: 302")).toEqual({
    pt: 96,
    bold: true,
    colour: "accent1",
    rgb: "2B6F5E",
    side: "ctr",
  });
});

const NOTE = { size: 12, bold: true, color: { slot: "accent2" } } as const;

it("writes a new note in the look of the deck's notes of about its size", async () => {
  const noted = FIGURES.map((s, i) =>
    i === 0 ? s : { ...s, pieces: [...s.pieces, textBox(6.0, 0.5, words(`From the climbers' log, week ${i}`, NOTE, "r"))] },
  );
  expect(await drawn(noted, "text box · x 0.90 y 6.00 w 11.50 h 0.50 · text 13 pt: From the climbers' log, week 4")).toEqual({
    pt: 13,
    bold: true,
    colour: "accent2",
    rgb: "C46A1B",
    side: "r",
  });
});

it("gives a new note on a dark slide its text colour where the notes' own cannot be read there", async () => {
  const dim = { ...NOTE, color: { slot: "accent4" } } as const;
  const noted = FIGURES.map((s, i) =>
    i === 0
      ? { ...s, darkColorMap: true }
      : { ...s, pieces: [...s.pieces, textBox(6.0, 0.5, words(`From the climbers' log, week ${i}`, dim, "r"))] },
  );
  expect(await drawn(noted, "text box · x 0.90 y 6.00 w 11.50 h 0.50 · text 12 pt: From the climbers' log, week 4")).toEqual({
    pt: 12,
    bold: true,
    colour: "tx1",
    rgb: "FFFFFF",
    side: "r",
  });
});
