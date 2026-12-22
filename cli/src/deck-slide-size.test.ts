// A deck's slides take another size in one save, the layouts' pieces in proportion, with each piece that no longer
// fits named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { type DeckModel, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, masterPictureOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;

/** The file on disk as the deck's own model reads it, with its presentation part's text. */
function model(file: string): { readonly deck: DeckModel; readonly pres: string } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const pres = partXml(opened.doc, deck.model.part);
  return { deck: deck.model, pres: pres?.ok === true ? pres.xml.text : "" };
}

const notesSize = (pres: string): string => /<p:notesSz [^>]*\/>/u.exec(pres)?.[0] ?? "";

/** deck.md's slide size, as it shows a generated deck's, written as `to`. */
function resize(file: string, to: string): void {
  const path = join(`${file}.ao`, "deck.md");
  const text = readFileSync(path, "utf8");
  const next = text.replace("13.33 × 7.50 in (16:9)", to);
  if (next === text) throw new Error("deck.md shows no slide size of 13.33 × 7.50 in");
  writeFileSync(path, next);
}

describe("a changed slide size", () => {
  it("is written, and the notes pages keep their own size", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    const notes = notesSize(model(file).pres);
    await ao("open", file);
    resize(file, "10.00 × 7.50 in");
    const save = await ao("save", file);
    const after = model(file);
    expect({
      exit: save.exit,
      size: [after.deck.size.cx, after.deck.size.cy],
      notes: notesSize(after.pres),
    }).toEqual({ exit: 0, size: [10 * EMU, 7.5 * EMU], notes });
  });

  it("keeps a master's picture at its own aspect, its centre moved in proportion", async () => {
    const file = written("Deck.pptx", masterPictureOn(generatedDeck("briefing.6")));
    await ao("open", file);
    resize(file, "10.00 × 7.50 in");
    await ao("save", file);
    const d = model(file).deck;
    const logo = d.masters[0]?.shapes.find((p) => p.name === "Logo")?.box;
    // Planted 2.00 × 1.00 in, centred at x 12.00 of 13.33 in and y 0.70 of 7.50 in.
    expect({
      width: d.size.cx,
      aspect: logo === undefined ? null : (logo.w / logo.h).toFixed(3),
      centre:
        logo === undefined
          ? null
          : [((logo.x + logo.w / 2) / EMU).toFixed(2), ((logo.y + logo.h / 2) / EMU).toFixed(2)],
    }).toEqual({ width: 10 * EMU, aspect: "2.000", centre: ["9.00", "0.70"] });
  });
});

describe("a save that changed the slide size", () => {
  it("names each piece the new size leaves past an edge, over another piece or drawn smaller", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    // Left of the content placeholder, which the layout's narrower box then moves over it.
    pieceAdded(file, 2, "text box · x 0.20 y 2.50 w 0.60 h 0.50: Note");
    await ao("save", file);
    const note = /^\{([a-z0-9]+)\} [^\n]*: Note$/mu.exec(readFileSync(slidePath(file, 2), "utf8"));
    resize(file, "10.00 × 7.50 in");
    const save = await ao("save", file);
    const lines = save.text.split("\n");
    const on = (n: number, ...words: string[]): boolean =>
      lines.some((l) => l.startsWith(`- slides/0${n}-`) && words.every((w) => l.includes(w)));
    // The picture of slide 3 and the table of slide 4 end at x 12.42 in: 2.42 in past a 10.00 in slide.
    expect({
      note: note !== null,
      picture: on(3, "2.42 in past the right edge"),
      table: on(4, "2.42 in past the right edge"),
      smaller: on(2, "drawn smaller"),
      over: on(2, `now over {${note?.[1] ?? "?"}}`),
    }).toEqual({ note: true, picture: true, table: true, smaller: true, over: true });
  });
});
