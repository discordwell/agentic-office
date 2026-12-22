// Words that no text size fits into their box are told the taller box that holds them, where the slide has room under
// it: its row grows with it, and what stands under the row moves down. A slide with no such room is told a larger box, or another slide for a part.
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import type { GPiece } from "@agentic-office/bench/generator/pptx";
import { box } from "@agentic-office/bench/generator/pptx";

afterEach(removeCopies);

const NOTE =
  "The first ferry leaves at 05:40 from Monday until Friday. The crew meet the bosun at the foot of the ramp half an hour before, in winter gear, with a charged radio, and count the lorries aloud as they come on board.";

/** A box of `words` in a row at `y`, 0.80 in high, at `x`. */
const card = (name: string, x: number, y: number, words: string): GPiece => ({ ...boxOf(name, y, words), box: box(x, y, 2.6, 0.8) });
/** Two cards at `y` and a line of text under them. */
const deck = (y: number): string =>
  written(
    "Ramp.pptx",
    smallDeck("Ramp", [
      { layout: "Title Only", pieces: [titleOf("At the ramp")] },
      {
        layout: "Title Only",
        pieces: [titleOf("Two changes"), card("Start", 1, y, "Start early"), card("Rest", 4, y, "Rest longer"), boxOf("Desk", y + 1.2, "Ask the duty desk")],
      },
    ]),
  );

/** The save's last line on the overflow once the first card holds the note. */
async function told(y: number): Promise<string> {
  const file = deck(y);
  await ao("open", file);
  edit(file, 2, /Start early$/u, (l) => l.replace("Start early", NOTE));
  const lines = (await ao("save", file)).text.split("\n");
  return lines.findLast((l) => l.includes("overflows by")) ?? "";
}

describe("words that no text size fits into their box", () => {
  it("are told the height of the row that holds them, and where what is under it goes", async () => {
    expect(await told(2)).toMatch(
      /\(needs (\d\.\d\d) in\): write `h \d\.\d[05]` for `h 0\.80` on lines \d+ and \d+, and `y \d\.\d\d` for `y 3\.20` on line \d+, which keeps its words and their size; else, as no text size down to \d+ pt fits, give it a larger box, or move part of its words to another slide/u,
    );
  });

  it("are told a larger box or another slide where the slide has no room under the row", async () => {
    expect(await told(4)).toMatch(/\(needs \d\.\d\d in\): no text size down to \d+ pt fits; give it a larger box, or move part of its words to another slide/u);
  });
});
