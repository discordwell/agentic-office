// A text box whose words are a slide number's field, `⟦slide number⟧`, is refused with the lines that put the number in
// the deck's own place; so is a footer with the field among its words. Neither writes the characters.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { deckLineSet, deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const deck = (): Promise<string> => deckOf("Wexcombe.pptx", [pointSlide("Wexcombe at dusk")]);
const whys = (text: string): string[] =>
  text.split("\n").flatMap((l) => /^- \S+ line \d+: not written: (.*)$/u.exec(l)?.[1] ?? []);
const WHY =
  "a number is a field in the deck's number place: write `slide numbers: on` in deck.md, or a `slide number` line on this slide";
const BOX = "text box · x 11.00 y 6.40 w 1.50 h 0.40";
/** Whether a slide's text in the saved file holds the field's name as characters. */
const typed = (file: string): boolean => {
  const { deck: d, xml } = savedDeck(file);
  return d.slides.some((s) => xml(s.part).includes("⟦"));
};

it("a new text box, and one that stands, are told the lines that number a slide", async () => {
  const file = await deck();
  pieceAdded(file, 2, `${BOX}: ⟦slide number⟧`);
  const fresh = await ao("save", file);
  edit(file, 2, /^text box · /u, () => `${BOX}: two`);
  await ao("save", file);
  edit(file, 2, /^\{[a-z0-9]+\} text box · /u, (l) => l.replace(/: two$/u, ": Page ⟦slide number⟧"));
  const standing = await ao("save", file);
  expect({ fresh: whys(fresh.text), standing: whys(standing.text), typed: typed(file) }).toEqual({
    fresh: [WHY],
    standing: [WHY],
    typed: false,
  });
});

it("a text box on a new slide is told the same", async () => {
  const file = await deck();
  const path = join(`${file}.ao`, "slides/03.md");
  writeFileSync(path, `${pointSlide("Orvane")}${BOX}: ⟦slide number⟧\n`);
  const saved = await ao("save", file);
  expect({ said: whys(saved.text), typed: typed(file) }).toEqual({ said: [WHY], typed: false });
});

it("a footer with the field among its words is told the line beside it", async () => {
  const file = await deck();
  deckLineSet(file, "footer", "Wexcombe · ⟦slide number⟧");
  const saved = await ao("save", file);
  expect({ said: whys(saved.text), kept: readFileSync(join(`${file}.ao`, "deck.md"), "utf8").includes("Wexcombe · ⟦") }).toEqual({
    said: [expect.stringMatching(/write `slide numbers: on` on the line under this one, and the words alone here$/u)],
    kept: true,
  });
});
