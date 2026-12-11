// A row of equal boxes wraps its labels alike, on a new deck: a timeline of eight steps whose longest dates do not fit
// one line at the smallest size a card's words take draws every date on as many lines as the longest takes, so the
// words under the dates start level. Lines are counted by the deck's own fit of the saved file, as PowerPoint sets
// the text.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { fitSlide, packMetrics } from "@agentic-office/service/core/fit";
import { pieceAt, readDeck } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const DATES = [
  "4 May 2027",
  "18 September 2027",
  "2 June 2027",
  "27 November 2027",
  "9 July 2027",
  "21 December 2027",
  "1 March 2028",
  "30 September 2028",
];

/** Each date's lines in the saved deck's second slide, by the fit of its text box's first paragraph. */
function dateLines(file: string): Map<string, number> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const slide = deck.model.slides[1];
  if (slide === undefined) throw new Error("no second slide");
  const out = new Map<string, number>();
  for (const b of fitSlide(deck.model, slide, packMetrics()).bodies) {
    const first = pieceAt(slide.pieces, b.path)?.text?.paragraphs[0];
    const words = (first?.runs ?? []).map((r) => (r.kind === "text" ? r.text : " ")).join("");
    const date = DATES.find((d) => words.replace(/\s+/gu, " ").trim() === d);
    if (date !== undefined) out.set(date, b.layout.lines[0] ?? 0);
  }
  return out;
}

describe("a new timeline whose dates do not all fit one line", () => {
  it("draws every date on as many lines as the longest takes", async () => {
    const file = written("Plan.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const steps = DATES.map((d, i) => `  - heading: ${d}\n    text: Stage ${i + 1} opens`).join(
      "\n",
    );
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      `# slide · layout "Title Only"\ntitle: Eight stages\npieces · timeline\n${steps}\n`,
    );
    const saved = await ao("save", file);
    const lines = dateLines(file);
    expect({
      saved: saved.exit,
      dates: lines.size,
      wraps: Math.max(...lines.values()) > 1,
      alike: new Set(lines.values()).size,
    }).toEqual({ saved: 0, dates: DATES.length, wraps: true, alike: 1 });
  });
});
