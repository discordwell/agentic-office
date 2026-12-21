// What a save that sets the footer or the slide numbers says: the slides that show them, that a number counts itself,
// what a slide added later gets, the slide with neither and why, the layouts that gained a place, and the text boxes
// at the foot that say the footer's words or the slide's number a second time, which it names and leaves.
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { blankSlide, deckLineSet, deckOf, footOf, pointSlide } from "./testing/foot.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** The receipt's lines under its head on the deck's foot. */
function footSaid(text: string): string[] {
  const lines = text.split("\n");
  const from = lines.indexOf("The deck's footer and slide numbers:") + 1;
  if (from === 0) return [];
  const rest = lines.slice(from);
  const end = rest.findIndex((l) => !l.startsWith("- "));
  return rest.slice(0, end < 0 ? rest.length : end);
}

it("says which slides show both, what a later slide gets, why a slide has neither, and the layouts that gained a place", async () => {
  const file = await deckOf("Tarnhollow.pptx", [pointSlide("Tarnhollow"), blankSlide("Orvane bank")]);
  deckLineSet(file, "slide numbers", "on");
  deckLineSet(file, "footer", "Tarnhollow survey");
  const saved = await ao("save", file);
  expect({ said: footSaid(saved.text), proven: /Proven unchanged: .*the layouts/u.test(saved.text) }).toEqual({
    said: [
      "- The footer and the slide number are on slides 2-3, each number a field that counts itself; a slide added later gets both",
      "- Slide 1 has neither: it is a title slide",
      '- The layouts "Section Header" and "Blank" gained a footer and slide number place from their master',
    ],
    proven: false,
  });
});

it("names the text boxes that say the footer or the number a second time, and leaves them", async () => {
  const foot = (n: number): string[] => [
    `text box · x 0.60 y 6.85 w 5.00 h 0.35 · text 10 pt: Tarnhollow survey`,
    `text box · x 9.00 y 6.85 w 1.20 h 0.35 · text 10 pt: Page ${n}`,
  ];
  const file = await deckOf("Tarnhollow.pptx", [pointSlide("Tarnhollow"), pointSlide("Orvane bank")]);
  for (const n of [2, 3]) for (const line of foot(n)) pieceAdded(file, n, line);
  await ao("save", file);
  deckLineSet(file, "footer", "Tarnhollow survey");
  deckLineSet(file, "slide numbers", "on, title slides too");
  const saved = await ao("save", file);
  const twice = footSaid(saved.text).filter((l) => l.includes(" also show "));
  const two = "\\{\\w+\\}, \\{\\w+\\}";
  expect({ exit: saved.exit, twice, footers: footOf(file).map((s) => s.footer) }).toEqual({
    exit: 0,
    twice: [
      expect.stringMatching(
        new RegExp(`^- Slides 2-3 also show the footer's words in a text box \\(${two}\\): delete those lines, or each slide shows them twice$`, "u"),
      ),
      expect.stringMatching(
        new RegExp(`^- Slides 2-3 also show a typed number \\(${two}\\): delete those lines, or each slide shows two$`, "u"),
      ),
    ],
    footers: [null, "Tarnhollow survey", "Tarnhollow survey"],
  });
});

it("says that no slide shows its number once they are off", async () => {
  const file = await deckOf("Tarnhollow.pptx", [pointSlide("Tarnhollow")]);
  deckLineSet(file, "slide numbers", "off");
  expect(footSaid((await ao("save", file)).text)).toEqual([
    "- No slide shows its number, and a slide added later gets none",
  ]);
});
