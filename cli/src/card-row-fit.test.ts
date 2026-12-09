// Cards in a row that the engine sizes to their tallest text (deck.shapes with `arrange`): each card's fit says it
// fits, its rounded corner's text rectangle counted, whether its words are measured or approximate (an arrow the
// metrics lack). On decks python-pptx and PowerPoint wrote, and on one ao's own deck generator wrote (the add-from-data
// task's) at the row that task's cards take.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import type { DraftRev, Emu, NewShape, OpId, ProposalId } from "@agentic-office/types";
import {
  bindDeckAnchors,
  DEFAULT_LIMITS,
  mintInitialDeckAnchors,
  openPackage,
} from "@agentic-office/service/core";
import { applyDeckWrites } from "@agentic-office/service/core/deck-write";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import { readDeck } from "@agentic-office/service/core/pml";
import { TASKS } from "./testing/tasks.ts";

const IN = 914_400;
const PYTHON_PPTX = join(import.meta.dirname, "testing/python-pptx-notes.pptx");
/** PowerPoint 2013 wrote it (its docProps/app.xml), 10 by 5.63 in. */
const POWERPOINT = join(TASKS, "q2-deck-accessible-publish/public.pptx");
/** ao's own deck generator wrote it (its docProps/app.xml). */
const GENERATED = join(TASKS, "q-deck-add-from-data/authored.pptx");

/** A label over a 36 pt figure, as a card of figures is sent. */
const card = (label: string, figure: string): NewShape => ({
  geometry: "roundRect",
  paragraphs: [
    { text: label, sizePt: null, bold: null, color: null },
    { text: figure, sizePt: 36, bold: true, color: "accent1" },
  ],
  fill: null,
  line: null,
  color: null,
  sizePt: null,
  bold: null,
  align: null,
  box: null,
  slots: null,
});

const ARROWS = [
  card("Jobs per technician per day", "4.1 → 5.0"),
  card("First-time fix rate", "71% → 82%"),
  card("Travel hours per week", "11.5 → 8.6"),
];
const WORDS = [
  card("Jobs per technician per day", "4.1 to 5.0"),
  card("First-time fix rate", "71% to 82%"),
  card("Travel hours per week", "11.5 to 8.6"),
];

/** The fit of each card added in a row over `area` on slide `n`, as core/fit measures the written deck. */
function cardFits(
  file: string,
  n: number,
  shapes: readonly NewShape[],
  area: readonly [number, number, number, number],
): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const read = readDeck(opened.doc);
  if (!read.ok) throw new Error(read.refusal.reason);
  let seed = 7;
  const anchors = mintInitialDeckAnchors(read.model, {
    bytes: (k) => Uint8Array.from({ length: k }, () => (seed = (seed * 75 + 74) % 65_537) & 255),
  });
  const slide = read.model.slides[n - 1];
  const anchor = slide && bindDeckAnchors(read.model, anchors).anchorOf(slide.key, "slide", []);
  if (!anchor) throw new Error(`no anchor for slide ${n}`);
  const [x, y, w, h] = area.map((v) => Math.round(v * IN) as Emu) as [Emu, Emu, Emu, Emu];
  const r = applyDeckWrites(
    { doc: opened.doc, deck: read.model, anchors },
    [
      {
        op: "add_shapes",
        anchor,
        shapes,
        arrange: "row",
        columns: null,
        area: { x, y, w, h },
        gap: null,
        height: null,
        group: null,
        rows: null,
      },
    ],
    {
      base: 0 as DraftRev,
      draft: 1 as DraftRev,
      proposal: "p" as ProposalId,
      firstOp: 1 as OpId,
      classes: true,
      usedParts: new Set<string>(),
      fonts: packMetrics(),
    },
  );
  if (!r.ok) throw new Error(`refused: ${JSON.stringify(r)}`);
  const s = r.next.deck.slides[n - 1];
  if (s === undefined) throw new Error(`no slide ${n} after the write`);
  const at = s.pieces.length - shapes.length;
  return s.pieces.slice(at).map((p, k) => {
    if (p.text === null) return "no text";
    const l = layoutBody(p.text, p.box, r.next.deck, s, { piece: [at + k] }, packMetrics());
    return `${l.status}, ${l.metrics}`;
  });
}

describe("cards in a row sized to their text", () => {
  it("fit, with figures the metrics measure, on a deck python-pptx wrote", () => {
    expect(cardFits(PYTHON_PPTX, 4, WORDS, [0.5, 3.6, 9, 3])).toEqual([
      "fits, measured",
      "fits, measured",
      "fits, measured",
    ]);
  });

  it("fit, with an arrow in each figure that makes the fit approximate, on a deck python-pptx wrote", () => {
    expect(cardFits(PYTHON_PPTX, 4, ARROWS, [0.5, 3.6, 9, 3])).toEqual([
      "fits, approximate",
      "fits, approximate",
      "fits, approximate",
    ]);
  });

  it("fit, with figures the metrics measure, on a deck PowerPoint wrote", () => {
    expect(cardFits(POWERPOINT, 2, WORDS, [0.5, 1.5, 9, 3])).toEqual([
      "fits, measured",
      "fits, measured",
      "fits, measured",
    ]);
  });

  it("fit, with an arrow in each figure that makes the fit approximate, on a deck PowerPoint wrote", () => {
    expect(cardFits(POWERPOINT, 2, ARROWS, [0.5, 1.5, 9, 3])).toEqual([
      "fits, approximate",
      "fits, approximate",
      "fits, approximate",
    ]);
  });

  it("fit in the 11.5 by 3 in row of a deck ao's generator wrote, figures with arrows", () => {
    expect(cardFits(GENERATED, 10, ARROWS, [0.92, 2, 11.5, 3])).toEqual([
      "fits, approximate",
      "fits, approximate",
      "fits, approximate",
    ]);
  });
});
