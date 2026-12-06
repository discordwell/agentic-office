// Words against what a master draws, by its ink, on generated decks whose master draws a see-through picture at x 0
// y 6.50 in, 13.33 × 1.00 in: its ink a band from y 6.90 in, and right of x 10.66 in a mark from its top. A line
// that holds words is a fault over that ink, or less than 0.03 in above it: PowerPoint may draw a line that much
// lower than the folder lays it out.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { masterPictureOn, wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";

afterEach(removeCopies);

/** The facts on the line of slide n's text box at x, y. */
function lineFacts(file: string, n: number, x: string, y: string): string[] {
  const line = readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .find((l) => l.includes(` · x ${x} y ${y} w 6.00 h 1.00`));
  if (line === undefined) throw new Error(`slide ${n} shows no text box at x ${x} y ${y}`);
  return (line.split(": ")[0] ?? "").split(" · ");
}

/** The facts about the master's picture on that line. */
const factsOf = (file: string, n: number, x: string, y: string): string[] =>
  lineFacts(file, n, x, y).filter((f) => f.includes("the master's picture"));

const PICTURE = "the master's picture";
/** A fact with the width of the span it names left out: the words' own, which their font sets. */
const unsized = (f: string): string => f.replace(/ w \d+\.\d\d /u, " w N ");

describe("words against the ink a master's picture draws", () => {
  it("judges each line that holds words against the ink under it, PowerPoint's margin above it", async () => {
    let bytes = masterPictureOn(generatedDeck("briefing.6"), bandPng(200, 100, 40, 160));
    // A line from y 6.45 to 6.75 in: over the picture's see-through part only, 0.15 in above its band.
    bytes = wordsBoxOn(bytes, 1, { x: 1, y: 6.4 });
    // The same line moved right, so that its words reach over the mark from x 10.66 in.
    bytes = wordsBoxOn(bytes, 1, { x: 8, y: 6.4 }, 0, "Words by the band reaching the mark");
    // A line from 6.58 to 6.88 in: 0.02 in above the band, within the margin.
    bytes = wordsBoxOn(bytes, 2, { x: 1, y: 6.53 });
    // Slide 1's first line, with two empty paragraphs under it that reach to 7.35 in and draw nothing.
    bytes = wordsBoxOn(bytes, 2, { x: 7, y: 6.4 }, 2);
    const file = written("Deck.pptx", bytes);
    await ao("open", file);
    expect({
      clear: factsOf(file, 1, "1.00", "6.40"),
      // The move, whatever room the slide's other pieces leave for it.
      near: factsOf(file, 2, "1.00", "6.53").map((f) => unsized(f.split(", but ")[0] ?? "")),
      // Nor are they drawn near the slide's foot.
      empty: lineFacts(file, 2, "7.00", "6.40").filter((f) =>
        /master's picture|^words drawn/u.test(f),
      ),
      mark: factsOf(file, 1, "8.00", "6.40").map((f) => f.split(", where ")[0]),
    }).toEqual({
      clear: [],
      near: [
        `words 0.02 in above ${PICTURE}, its ink under them at x 1.10 y 6.90 w N h 0.60, nearer than the 0.03 in by which PowerPoint may draw a line lower than this folder puts it, up 0.01 in clears it`,
      ],
      empty: [],
      mark: [`words over ${PICTURE}`],
    });
  });

  it("names words within the margin among the faults of a save that touches the slide", async () => {
    const file = written(
      "Deck.pptx",
      wordsBoxOn(masterPictureOn(generatedDeck("briefing.6"), bandPng(200, 100, 40, 160)), 2, {
        x: 1,
        y: 6.53,
      }),
    );
    await ao("open", file);
    edit(
      file,
      2,
      / · x 1\.00 y 6\.53 w 6\.00 h 1\.00 .*: Words by the band$/u,
      (l) => `${l}, again`,
    );
    const save = await ao("save", file);
    expect(
      save.text
        .split("\n")
        .some((l) =>
          /^- slides\/02-[a-z0-9]+\.md \{[a-z0-9]+\} text box: words 0\.02 in above /u.test(l),
        ),
    ).toBe(true);
  });
});
