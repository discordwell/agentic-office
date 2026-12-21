// A `slide number` or `footer` line written on a slide that stands adds the slide's own, a title slide's too, whose
// layout gains the place from its master: the number a field, the footer the line's words or the deck's. The line
// deleted takes it off again, and a line with a number typed as words is told what to write.
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { deckLineSet, deckOf, footOf, layoutsWith, pointSlide } from "./testing/foot.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const deck = (): Promise<string> => deckOf("Brannoch.pptx", [pointSlide("Brannoch at dusk")]);
const notWritten = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

it("adds a slide number and a footer to a title slide that stands, and takes them off with their lines", async () => {
  const file = await deck();
  pieceAdded(file, 1, "slide number");
  pieceAdded(file, 1, "footer: Brannoch, spring");
  const saved = await ao("save", file);
  const gained = layoutsWith(file, "sldNum").includes("Title Slide");
  expect({ exit: saved.exit, foot: footOf(file)[0], gained }).toEqual({
    exit: 0,
    foot: { footer: "Brannoch, spring", number: "field" },
    gained: true,
  });
  edit(file, 1, /^\{[a-z0-9]+\} slide number · /u, () => "");
  edit(file, 1, /^\{[a-z0-9]+\} footer · /u, () => "");
  const off = await ao("save", file);
  expect({ exit: off.exit, foot: footOf(file)[0] }).toEqual({
    exit: 0,
    foot: { footer: null, number: null },
  });
});

it("a footer line with no words shows the deck's footer", async () => {
  const file = await deck();
  deckLineSet(file, "footer", "Brannoch, spring");
  await ao("save", file);
  pieceAdded(file, 1, "footer");
  const saved = await ao("save", file);
  expect({ exit: saved.exit, feet: footOf(file).map((s) => s.footer) }).toEqual({
    exit: 0,
    feet: ["Brannoch, spring", "Brannoch, spring"],
  });
});

it("a slide number line beside deck.md's line that numbers the slide too is written once", async () => {
  const file = await deck();
  pieceAdded(file, 1, "slide number");
  deckLineSet(file, "slide numbers", "on, title slides too");
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: notWritten(saved.text), numbers: footOf(file).map((s) => s.number) }).toEqual({
    exit: 0,
    said: [],
    numbers: ["field", "field"],
  });
});

it("a slide number line with a number typed on it is told the line to write", async () => {
  const file = await deck();
  pieceAdded(file, 1, "slide number: 1");
  const saved = await ao("save", file);
  expect({ said: notWritten(saved.text), number: footOf(file)[0]?.number }).toEqual({
    said: [
      expect.stringMatching(
        /: not written: a slide number is a field that counts itself: write `slide number` alone on this line, or `slide numbers: on` in deck\.md$/u,
      ),
    ],
    number: null,
  });
});
