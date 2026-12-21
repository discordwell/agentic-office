// deck.md's `slide numbers:` line: `on` puts each slide's number, a field in the deck's own number place, on every
// slide but a title slide, one of a layout that has no such place among them; `on, title slides too` on every slide;
// `off` takes them away. The line says in brackets which slides show one, and the line as ao wrote it asks nothing.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { blankSlide, deckLine, deckLineSet, deckOf, footOf, layoutsWith, pointSlide, savedDeck } from "./testing/foot.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const KEY = "slide numbers";
const numbers = (file: string): (string | null)[] => footOf(file).map((s) => s.number);

/** A cover, a content slide, and a slide of the layout with no place of its own. */
const crossing = (): Promise<string> =>
  deckOf("Skelder.pptx", [pointSlide("Skelder at dusk"), blankSlide("Orvane from the bank")]);

describe("deck.md's slide numbers line", () => {
  it("on numbers every slide but the title slide with a field in the deck's own place, and says which", async () => {
    const file = await crossing();
    deckLineSet(file, KEY, "on");
    const saved = await ao("save", file);
    const again = await ao("save", file);
    expect({
      exit: saved.exit,
      numbers: numbers(file),
      gained: layoutsWith(file, "sldNum").includes("Blank"),
      line: deckLine(file, KEY),
      again: again.text.split("\n")[0],
    }).toEqual({
      exit: 0,
      numbers: [null, "field", "field"],
      gained: true,
      line: "on (slides 2-3; slide 1 is a title slide)",
      again: expect.stringMatching(/^Nothing to save: /u),
    });
  });

  it("on, title slides too numbers the title slide with them", async () => {
    const file = await crossing();
    deckLineSet(file, KEY, "on, title slides too");
    const saved = await ao("save", file);
    expect({ exit: saved.exit, numbers: numbers(file), line: deckLine(file, KEY) }).toEqual({
      exit: 0,
      numbers: ["field", "field", "field"],
      line: "on, title slides too (slides 1-3)",
    });
  });

  it("off takes every slide's number away, and a slide added later gets none", async () => {
    const file = await crossing();
    deckLineSet(file, KEY, "off");
    const saved = await ao("save", file);
    writeFileSync(join(`${file}.ao`, "slides/04.md"), pointSlide("Zorbel", "Two Content").replace("content:", "left:"));
    const later = await ao("save", file);
    expect({ exits: [saved.exit, later.exit], numbers: numbers(file), line: deckLine(file, KEY) }).toEqual({
      exits: [0, 0],
      numbers: [null, null, null, null],
      line: "off",
    });
  });

  it("numbers a slide added later on a layout no slide used", async () => {
    const file = await crossing();
    deckLineSet(file, KEY, "off");
    await ao("save", file);
    deckLineSet(file, KEY, "on");
    await ao("save", file);
    writeFileSync(join(`${file}.ao`, "slides/04.md"), pointSlide("Zorbel", "Two Content").replace("content:", "left:"));
    const later = await ao("save", file);
    expect({ exit: later.exit, numbers: numbers(file) }).toEqual({
      exit: 0,
      numbers: [null, "field", "field", "field"],
    });
  });

  it("numbers a slide written in the same save, whose own number and footer lines are taken as those it gets", async () => {
    const file = await deckOf("Orvane.pptx", [pointSlide("Orvane at dusk")]);
    deckLineSet(file, KEY, "off");
    await ao("save", file);
    deckLineSet(file, KEY, "on");
    deckLineSet(file, "footer", "Orvane, spring");
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      `${pointSlide("Orvane at dawn")}footer: Orvane, spring\nslide number\n`,
    );
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      said: saved.text.split("\n").filter((l) => l.includes(": not written: ")),
      feet: footOf(file).slice(1),
    }).toEqual({
      exit: 0,
      said: [],
      feet: [
        { footer: "Orvane, spring", number: "field" },
        { footer: "Orvane, spring", number: "field" },
      ],
    });
  });

  it("says which slides show one where some do not, and refuses a changed bracket, naming what to write", async () => {
    const file = await deckOf("Orvane.pptx", ["Dusk", "Dawn", "Noon"].map((t) => pointSlide(`Orvane at ${t}`)));
    edit(file, 3, /^\{[a-z0-9]+\} slide number · /u, () => "");
    await ao("save", file);
    const mixed = deckLine(file, KEY);
    deckLineSet(file, KEY, "on slides 2, 4 (slide 1 is a title slide)");
    const refused = await ao("save", file);
    const kept = numbers(file);
    deckLineSet(file, KEY, "on");
    const saved = await ao("save", file);
    expect({ mixed, exit: refused.exit, said: refused.text, kept, after: numbers(file), last: saved.exit }).toEqual({
      mixed: "on slides 2, 4 (off on 3; slide 1 is a title slide)",
      exit: 1,
      said: expect.stringMatching(
        /^- deck\.md line \d+: not written: .*write `slide numbers: on`, `slide numbers: off` or `slide numbers: on, title slides too`.*`slide number` line in its own file$/mu,
      ),
      kept: [null, "field", null, "field"],
      after: [null, "field", "field", "field"],
      last: 0,
    });
  });
});

it("a place a layout gains is the master's, with no box of its own", async () => {
  const file = await crossing();
  deckLineSet(file, KEY, "on");
  await ao("save", file);
  const { deck, xml } = savedDeck(file);
  const blank = deck.masters.flatMap((m) => m.layouts).find((l) => l.name === "Blank");
  const sp = xml(blank?.part ?? deck.part).split("<p:sp>").find((s) => s.includes('type="sldNum"')) ?? "";
  const master = deck.masters[0]?.placeholders.find((p) => p.type === "sldNum")?.box;
  const slide = deck.slides[2]?.pieces.find((p) => p.placeholder?.type === "sldNum");
  expect({ own: /<p:spPr\/>/u.test(sp), field: /type="slidenum"/u.test(sp), from: slide?.boxFrom, box: slide?.box }).toEqual({
    own: true,
    field: true,
    from: "master",
    box: master,
  });
});
