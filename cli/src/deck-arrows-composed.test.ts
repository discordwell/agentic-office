// An arrow named by the words of two cards the same save composes, `pieces · row` and under it `arrow from "Sow" to
// "Lift"`, on a new slide or one that stands: the cards have no anchor before the save makes them, so its second pass
// draws the arrow. Words that no card and no box holds are named, as ever, and the cards are made.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const CARDS = ["pieces · row · x 0.60 y 2.00 w 12.00 h 1.60", "  - heading: Sow", "    text: in rows", "  - heading: Lift", "    text: in May"];
let file = "";

beforeEach(async () => {
  file = written("Leek year.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
});

const slide = (name: string, lines: readonly string[]): void =>
  writeFileSync(join(`${file}.ao`, "slides", name), `${['# slide · layout "Title Only"', "title: Leeks", ...lines].join("\n")}\n`);

/** The connectors of slide 2, each with the words of the boxes it is glued to. */
function arrows(): string[][] {
  const xml = deckPart(file, "/ppt/slides/slide2.xml");
  const words = new Map(
    [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map(([s]) => [/ id="(\d+)"/u.exec(s)?.[1], /<a:t>([^<]*)</u.exec(s)?.[1]] as const),
  );
  return [...xml.matchAll(/<p:cxnSp>.*?<\/p:cxnSp>/gsu)].map(([x]) =>
    ["stCxn", "endCxn"].map((e) => words.get(new RegExp(`<a:${e} id="(\\d+)"`, "u").exec(x)?.[1]) ?? ""),
  );
}

describe("an arrow between two cards of the same save", () => {
  it("is drawn on a new slide", async () => {
    slide("01a.md", [...CARDS, 'arrow from "Sow" to "Lift": then']);
    const s = await ao("save", file);
    expect(s.text).not.toContain("Not written");
    expect(s.exit).toBe(0);
    expect(arrows()).toEqual([["Sow", "Lift"]]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is drawn on a slide that stands, from a box it has too", async () => {
    slide("01a.md", ["text box · x 0.60 y 5.00 w 3.00 h 0.50: Rake the bed"]);
    expect((await ao("save", file)).exit).toBe(0);
    pieceAdded(file, 2, [...CARDS, 'arrow from "Rake the bed" to "Sow"', 'arrow from "Sow" to "Lift"'].join("\n"));
    const s = await ao("save", file);
    expect(s.text).not.toContain("Not written");
    expect(s.exit).toBe(0);
    expect(arrows().sort()).toEqual([["Rake the bed", "Sow"], ["Sow", "Lift"]]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is named where no card holds its words, and the cards are made", async () => {
    slide("01a.md", [...CARDS, 'arrow from "Sow" to "Reap"']);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain('no piece of this slide holds the words "Reap"');
    expect(arrows()).toEqual([]);
    expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("<a:t>Lift</a:t>");
  });
});
