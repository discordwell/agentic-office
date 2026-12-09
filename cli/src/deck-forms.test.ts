// Line forms a deck save takes, on generated decks and the starter: a chart's data labels of their own words, where a
// chart keeps its points, a picture from an image file beside the deck, on a slide or a new slide's file, and a
// superscript.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import {
  ao,
  edit,
  notesLine,
  notesOf,
  reread,
  slidePath,
  slideWith,
} from "./testing/deck-folder.ts";
import { chartLabelOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a chart's data labels", () => {
  it("shows a label's own words, and counts them when a category says the same", async () => {
    const file = written("Deck.pptx", chartLabelOn(generatedDeck("briefing.12"), 2, "FY25"));
    await ao("open", file);
    const n = slideWith(file, /^ +categories: /mu);
    const shown = /^ +label "[^"]*" 2: FY25$/mu.test(readFileSync(slidePath(file, n), "utf8"));
    edit(file, n, /^ +categories: /u, (l) => l.replace(" FY25 ", " FY 2025 "));
    const save = await ao("save", file);
    const after = await reread(file, n);
    expect({
      shown,
      head: save.text.split("\n")[0],
      category: /^ +categories: [^\n]* FY 2025 /mu.test(after),
      label: /^ +label "[^"]*" 2: FY25$/mu.test(after),
    }).toEqual({
      shown: true,
      head: "Saved Deck.pptx: 1 change written.",
      category: true,
      label: true,
    });
  });
});

describe("a chart's own workbook", () => {
  it("says, after a save writes a chart's values, whether the chart's own workbook holds them", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    const n = slideWith(file, /^ +series "/mu);
    edit(file, n, /^ +series "/u, (l) => l.replace(/: [\d.]+/u, ": 9.99"));
    const save = await ao("save", file);
    const differs = /⚑ its points differ from its own workbook/u.test(await reread(file, n));
    expect({
      said: save.text.includes(
        differs
          ? "its points differ from its own workbook"
          : "its own workbook holds the points written too",
      ),
    }).toEqual({ said: true });
  });
});

describe("line forms the save accepts", () => {
  it("adds a picture from an image file beside the deck, with its alt text", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    writeFileSync(join(dirname(file), "mark.png"), pngOf({ w: 24, h: 24, bands: ["1F4E79"] }));
    await ao("open", file);
    edit(
      file,
      2,
      /^notes \{/u,
      (l) => `picture · x 1.00 y 1.00 w 1.00 h 1.00: mark.png\n  alt: A blue mark\n${l}`,
    );
    const save = await ao("save", file);
    const after = await reread(file, 2);
    expect({
      head: save.text.split("\n")[0],
      picture: /^\{[a-z0-9]+\} picture\b[^\n]* · x 1\.00 y 1\.00 w 1\.00 h 1\.00/mu.test(after),
      alt: after.includes("alt: A blue mark"),
    }).toEqual({ head: "Saved Deck.pptx: 1 change written.", picture: true, alt: true });
  });

  it("adds a picture written on a new slide's file after its title, not as the title's words", async () => {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(dirname(file), "mark.png"), pngOf({ w: 24, h: 24, bands: ["1F4E79"] }));
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      '# slide · layout "Title Only"\ntitle: A mark\npicture · x 1.00 y 2.00 w 1.00 h 1.00: mark.png\n  alt: A blue mark\n',
    );
    const save = await ao("save", file);
    const after = await reread(file, 2);
    expect({
      exit: save.exit,
      // The title holds its words and no paragraph of the picture's line.
      title: after.includes("A mark") && !/^ +\{[a-z0-9]+\} (?:• )?picture · /mu.test(after),
      picture: /^\{[a-z0-9]+\} picture\b[^\n]* · x 1\.00 y 2\.00 w 1\.00 h 1\.00/mu.test(after),
      alt: after.includes("alt: A blue mark"),
    }).toEqual({ exit: 0, title: true, picture: true, alt: true });
  });

  it("writes a tab from the sign ⇥ the folder prints for one, not the sign itself", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    edit(file, n, line, (l) => `${l.trimEnd()}⇥Q4`);
    await ao("save", file);
    const notes = notesOf(await reread(file, n));
    expect({ tab: /[^\\]⇥Q4$/mu.test(notes), sign: notes.includes("\\⇥") }).toEqual({
      tab: true,
      sign: false,
    });
  });

  it("writes a superscript in the form the Word folder writes it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    edit(file, n, line, (l) => `${l.trimEnd()}<sup>2</sup>`);
    const save = await ao("save", file);
    expect({
      head: save.text.split("\n")[0],
      held: /<sup>2<\/sup>$/mu.test(notesOf(await reread(file, n))),
    }).toEqual({ head: "Saved Deck.pptx: 1 change written.", held: true });
  });
});
