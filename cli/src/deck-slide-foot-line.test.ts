// A `slide number` or `footer` line written on a slide that stands adds the slide's own, a title slide's too, whose
// layout gains the place from its master: the number a field, the footer the line's words or the deck's. The line
// deleted takes it off again; a figure typed on a number's line is read as the number, and words are told what to write. The line is read wherever
// it stands in the file, under a new slide's text box and under a slide's notes too.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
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

it("a slide number line alone under a new slide's text box or a slide's notes is the slide's number, not their words", async () => {
  const file = await deckOf("Brannoch.pptx", [
    `${pointSlide("Brannoch at dusk")}text box · x 1.00 y 5.00 w 6.00 h 0.50: Zorbel by lamplight\nslide number\n`,
  ]);
  const fresh = readFileSync(slidePath(file, 2), "utf8");
  writeFileSync(slidePath(file, 1), `${readFileSync(slidePath(file, 1), "utf8").trimEnd()}\nslide number\n`);
  const saved = await ao("save", file);
  expect({
    box: / text box · .*: Zorbel by lamplight$/mu.test(fresh),
    said: notWritten(saved.text),
    numbers: footOf(file).map((s) => s.number),
  }).toEqual({ box: true, said: [], numbers: ["field", "field"] });
});

it("a slide number line with a figure typed on it is the slide's number, and says so", async () => {
  const file = await deck();
  pieceAdded(file, 1, "slide number: 1");
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: notWritten(saved.text), number: footOf(file)[0]?.number }).toEqual({
    exit: 0,
    said: [],
    number: "field",
  });
  expect(saved.text).toMatch(/line \d+: `slide number: 1` is read as `slide number`, a field that counts itself$/mu);
});

it("a slide number line with words typed on it is told the line to write", async () => {
  const file = await deck();
  pieceAdded(file, 1, "slide number: Page 1");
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
