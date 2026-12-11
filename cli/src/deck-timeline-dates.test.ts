// A row of equal boxes starts the words under its labels level by its layout, on new decks: a timeline's dates are
// never broken by hand, so a date that fits its box on one line stays on one, each takes the lines its box wraps it
// into, nothing is cut, and the words under the dates start at one height whatever each date's lines. Lines and
// heights are the deck's own fit of the saved file, as PowerPoint sets the text.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { pieceAt, readDeck } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Within this, 0.005 in, two lines start level. */
const LEVEL = 4_572;

interface Step {
  readonly lines: number;
  readonly broken: boolean;
  /** Where the words under the date start on the slide. */
  readonly under: number;
  readonly fits: boolean;
}

/** Each date's step in the saved deck's second slide, by the fit of its text box. */
function stepsOf(file: string, dates: readonly string[]): Map<string, Step> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const slide = deck.model.slides[1];
  if (slide === undefined) throw new Error("no second slide");
  const out = new Map<string, Step>();
  for (const b of fitSlide(deck.model, slide, packMetrics()).bodies) {
    const first = pieceAt(slide.pieces, b.path)?.text?.paragraphs[0];
    const runs = first?.runs ?? [];
    const words = runs.map((r) => (r.kind === "text" ? r.text : " ")).join("");
    const date = dates.find((d) => words.replace(/\s+/gu, " ").trim() === d);
    const lines = b.layout.lines[0] ?? 0;
    if (date !== undefined)
      out.set(date, {
        lines,
        broken: runs.some((r) => r.kind === "break"),
        under: b.box.y + (b.layout.words[lines]?.y ?? Number.NaN),
        fits: b.layout.status === "fits",
      });
  }
  return out;
}

/** A new deck whose second slide is a timeline of `dates`, saved: the save's exit and each date's step. */
async function timeline(dates: readonly string[]): Promise<{ saved: number; steps: Step[] }> {
  const file = written("Plan.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const steps = dates.map((d, i) => `  - heading: ${d}\n    text: Stage ${i + 1} opens`).join("\n");
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "Title Only"\ntitle: The stages\npieces · timeline\n${steps}\n`,
  );
  const saved = await ao("save", file);
  return { saved: saved.exit, steps: [...stepsOf(file, dates).values()] };
}

/** What a row of dates must show: each found, none broken, none cut, the words under them level. */
function laidOut(r: { saved: number; steps: Step[] }, count: number) {
  const unders = r.steps.map((s) => s.under);
  return {
    saved: r.saved,
    dates: r.steps.length === count,
    broken: r.steps.filter((s) => s.broken).length,
    cut: r.steps.filter((s) => !s.fits).length,
    level: Math.max(...unders) - Math.min(...unders) <= LEVEL,
  };
}

describe("a new timeline", () => {
  it("whose dates do not all fit one line wraps each as its box does, the words under them level", async () => {
    const dates = [
      "4 May 2027",
      "18 September 2027",
      "2 June 2027",
      "27 November 2027",
      "9 July 2027",
      "21 December 2027",
      "1 March 2028",
      "30 September 2028",
    ];
    const r = await timeline(dates);
    expect({
      ...laidOut(r, dates.length),
      wraps: Math.max(...r.steps.map((s) => s.lines)) > 1,
    }).toEqual({
      saved: 0,
      dates: true,
      broken: 0,
      cut: 0,
      level: true,
      wraps: true,
    });
  });

  it("of one-word, short and long dates keeps the short ones on one line, the words under every date level", async () => {
    const dates = [
      "Now",
      "Midsummer 2027",
      "3 October 2027",
      "2028",
      "19 January 2029",
      "Late 2029",
      "Late September 2030",
    ];
    const r = await timeline(dates);
    expect({
      ...laidOut(r, dates.length),
      spread: new Set(r.steps.map((s) => s.lines)).size > 1,
    }).toEqual({
      saved: 0,
      dates: true,
      broken: 0,
      cut: 0,
      level: true,
      spread: true,
    });
  });
});
