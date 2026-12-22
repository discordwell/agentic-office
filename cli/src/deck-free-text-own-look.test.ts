// A free text box's own look is its author's: big figures, words set beside them and captions share one class, so the
// colour, side and weight most of them take say nothing of any one, and no ⚑ measures a box by them, whichever kind the
// deck has most of. A placeholder is measured as before, and so is a colour outside the theme.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { openedAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "000000",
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

const title = (run: GRun): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [run] }] },
});

const words = (texts: readonly string[], run: Omit<GRun, "text">, align: "l" | "ctr", y = 2.1): GPiece => ({
  kind: "shape",
  name: "TextBox 2",
  textBox: true,
  box: box(0.9, y, 11.5, texts.length * 0.9),
  body: { paras: texts.map((text) => ({ runs: [{ ...run, text }], align })) },
});

const FIGURE = { size: 110, bold: true, color: { slot: "accent1" } } as const;
const CAPTION = { size: 20, bold: false, color: { slot: "dk1" } } as const;

/** Four slides of one big centred figure, with captions under each or none, one of three words set left, one odd one. */
const deck = (captions: readonly string[]): string => {
  const figure = (head: string, text: string): GSlide => ({
    layout: "Title Only",
    pieces: [
      title({ text: head }),
      words([text], FIGURE, "ctr"),
      ...captions.map((c, i) => words([c], CAPTION, "l", 4.6 + i)),
    ],
  });
  const file = {
    title: "Skiffs",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      figure("Skiffs out", "418"),
      figure("Cost of a skiff", "£9"),
      figure("Oars to hand", "6 to 4"),
      figure("Skiffs in repair", "17"),
      {
        layout: "Title Only",
        pieces: [
          title({ text: "Who rows" }),
          words(["Young.", "Early.", "Nearby."], { size: 44, bold: true, color: { slot: "dk2" } }, "l"),
        ],
      },
      {
        layout: "Title Only",
        pieces: [
          title({ text: "Where they row", color: { slot: "accent5" } }),
          words(["Upstream"], { size: 44, color: { rgb: "B03A2E" } }, "l"),
        ],
      },
    ],
    charts: [],
    media: [],
  } as const;
  return written("Skiffs.pptx", writePptx(file));
};

const flags = (text: string): string[] =>
  text
    .split("\n")
    .map((l) => l.trim())
    .filter((l) => /^⚑ .*(?:where the deck's |theme colour)/u.test(l));

it.each([
  ["words set otherwise than the deck's big figures", []],
  ["the big figures where captions set otherwise outnumber them", ["Counted at the slip", "From the rowing log"]],
])("flags no colour, side or weight of %s", async (_, captions) => {
  const file = deck(captions);
  await openedAsMade(file);
  const files = [1, 2, 3, 4, 5].map((n) => readFileSync(slidePath(file, n), "utf8"));
  expect(files.flatMap(flags)).toEqual([]);
});

it("still flags a title in another colour than the deck's titles, and a colour outside the theme", async () => {
  const file = deck([]);
  await openedAsMade(file);
  expect(flags(readFileSync(slidePath(file, 6), "utf8"))).toEqual([
    expect.stringMatching(/^⚑ in colour accent5 where the deck's titles are in colour /u),
    expect.stringMatching(/^⚑ colour B03A2E, not a theme colour/u),
  ]);
});
