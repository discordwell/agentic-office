// A deck save's receipt agrees with the file where the two can part, on generated decks: a copied slide hidden on its
// head line, one cell of a row written beside one that was not, a stale shown-only fact on a line, and a cell whose
// paragraphs would be more or fewer.
import { copyFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { cellParasOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const head = (text: string): string => text.split("\n")[0] ?? "";
const notWritten = (text: string): string[] =>
  text.split("\n").filter((l) => /[Nn]ot written:/u.test(l));

describe("a deck save's receipt agrees with the file", () => {
  it("says written a copy whose head line hides it, which the save's second pass hides", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const copy = join(`${file}.ao`, "slides", "03a.md");
    copyFileSync(slidePath(file, 3), copy);
    const text = readFileSync(copy, "utf8").replace(/^(# [^\n]*)$/mu, "$1 · hidden");
    writeFileSync(copy, text.replace("What residents see", "What riders see"));
    const save = await ao("save", file);
    const deckMd = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
    expect({
      notWritten: notWritten(save.text),
      hidden: /· hidden · What riders see/u.test(deckMd),
    }).toEqual({
      notWritten: [],
      hidden: true,
    });
  });

  it("says written a cell's words when a cell beside it in the row is not written", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 4, /^ {2}\| \{[a-z0-9]+\} Transit /u, (l) =>
      l.replace(" Transit |", " Transit fund |").replace(/(\$[\d.]+M) \|/u, "$1<x> |"),
    );
    const save = await ao("save", file);
    const lines = notWritten(save.text);
    expect({
      fund: lines.some((l) => l.includes("Transit fund")),
      tag: lines.some((l) => l.includes("<x>")),
      held: (await reread(file, 4)).includes(" Transit fund |"),
    }).toEqual({ fund: false, tag: true, held: true });
  });

  it("takes no change from a fact the folder only shows, carried stale on a line the agent rewrote", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(
      file,
      2,
      /^notes \{/u,
      (l) => `text box · x 0.04 y 6.80 w 4.00 h 0.50: Near the edge\n${l}`,
    );
    await ao("save", file);
    edit(file, 2, /: Near the edge$/u, (l) =>
      l
        .replace(/words drawn at x [\d.]+/u, "words drawn at x 9.99")
        .replace(": Near the edge", ": Close to the edge"),
    );
    const save = await ao("save", file);
    expect({ head: head(save.text), notWritten: notWritten(save.text) }).toEqual({
      head: "Saved Deck.pptx: 1 change written.",
      notWritten: [],
    });
  });

  it("names a cell's words that would make its paragraphs fewer, with the count it keeps", async () => {
    const file = written("Deck.pptx", cellParasOn(generatedDeck("briefing.6"), 4));
    await ao("open", file);
    edit(file, 4, /^ {2}\| \{[a-z0-9]+\} Transit ¶ Transit /u, (l) =>
      l.replace("Transit ¶ Transit", "Transit only"),
    );
    const save = await ao("save", file);
    expect(notWritten(save.text).some((l) => l.includes("holds 2 paragraphs"))).toBe(true);
  });
});
