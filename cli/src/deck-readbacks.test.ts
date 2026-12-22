// A deck save's receipt agrees with the file where the two can part, on generated decks: a copied slide hidden on its
// head line, one cell of a row written beside one that was not, a stale shown-only fact on a line, a cell whose
// paragraphs would be more or fewer, and a label's bold that a look the same save made now gives.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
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

  it("writes a cell's words that make its paragraphs fewer", async () => {
    const file = written("Deck.pptx", cellParasOn(generatedDeck("briefing.6"), 4));
    await ao("open", file);
    edit(file, 4, /^ {2}\| \{[a-z0-9]+\} Transit ¶ Transit /u, (l) =>
      l.replace("Transit ¶ Transit", "Transit only"),
    );
    const save = await ao("save", file);
    expect(notWritten(save.text)).toEqual([]);
    expect(await reread(file, 4)).toMatch(/^ {2}\| \{[a-z0-9]+\} Transit only \|/mu);
  });

  it("says written a label's words where a look the same save made gives every word its bold", async () => {
    const file = written("New.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const cards = (tone: string): string =>
      `# slide · layout "Title and Content"\ntitle: Three figures\ncontent: pieces · row\n- stat: 71%\n  label: Volunteers who return${tone}\n- stat: 18,420\n  label: Hours given${tone}\n- stat: 14%\n  label: Growth on 2025${tone}\n`;
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), cards(""));
    writeFileSync(join(`${file}.ao`, "slides", "01b.md"), cards("\n  tone: none"));
    writeFileSync(
      join(`${file}.ao`, "slides", "01c.md"),
      '# slide · layout "Title Only"\ntitle: In words\n',
    );
    await ao("save", file);
    // Free text on a third slide, not bold, makes the bold of the cards' text a look of the deck's.
    pieceAdded(file, 4, "text box · x 0.92 y 2.00 w 11.50 h 0.80: Savings rose from 10 to 20");
    edit(file, 2, /^ +\{[a-z0-9]+\} \*\*Hours given\*\*$/u, (l) =>
      l.replace("given", "given in 2026"),
    );
    const save = await ao("save", file);
    expect({
      exit: save.exit,
      notWritten: notWritten(save.text),
      held: /^ +\{[a-z0-9]+\} (\*\*)?Hours given in 2026(\*\*)?$/mu.test(await reread(file, 2)),
    }).toEqual({ exit: 0, notWritten: [], held: true });
  });
});
