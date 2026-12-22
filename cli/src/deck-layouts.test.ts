// A slide takes another layout by its name, keeps what the layout has no place for, and a deck's guide names the
// command for its look.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { bridgeDeck } from "./testing/bridge-deck.ts";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a piece the layout has no place for", () => {
  const SLIDE = [
    '# slide 2 · layout "Title and Content"',
    "title: Whelks landed in spring",
    "content:",
    "  • Jetty took 40 creels",
    "  • Slipway took 25",
    "",
  ].join("\n");

  /** A new deck of a cover and one slide of a title and bullets. */
  async function whelks(): Promise<string> {
    const file = written("Whelks.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), SLIDE);
    const save = await ao("save", file);
    if (save.exit !== 0) throw new Error(save.text);
    return file;
  }

  const relaid = (file: string, to: string): void =>
    edit(file, 2, /^# /u, (l) => l.replace('"Title and Content"', `"${to}"`));

  const contentIn = (text: string): string[] =>
    text.split("\n").filter((l) => /content · x|creels|Slipway/u.test(l)).map((l) => l.replace(/ · fits.*/u, ""));

  describe("a slide given a layout with no place for a piece", () => {
    it("keeps a title as well on a layout of no places", async () => {
      const file = await whelks();
      relaid(file, "Blank");
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toMatch(/\{\w+\} title, \{\w+\} content stay where they stood/u);
      const now = await reread(file, 2);
      expect(now).toContain("Whelks landed in spring");
      expect(contentIn(now)).toHaveLength(3);
    });

    it("reads a layout's name whatever its capitals, on a slide the deck has and on a new one", async () => {
      const file = await whelks();
      relaid(file, "title only");
      writeFileSync(join(`${file}.ao`, "slides", "02a.md"), '# slide · layout "section header"\ntitle: Winkles\n');
      const s = await ao("save", file);
      expect(s.exit, s.text).toBe(0);
      expect(await reread(file, 2)).toContain('layout "Title Only"');
      expect(await reread(file, 3)).toContain('layout "Section Header"');
    });

    it("names the deck's layouts where none has the name", async () => {
      const file = await whelks();
      relaid(file, "Two Pictures");
      const s = await ao("save", file);
      expect(s.exit).toBe(1);
      expect(s.text).toMatch(/no layout is named "Two Pictures": theme\.md lists the layouts, "Title Slide", /u);
    });
  });
});

describe("a deck about something else in its look", () => {
  const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");

  it("names the command under the count of a made deck's slides, with the deck's name in it", async () => {
    const file = written("Bridge.pptx", bridgeDeck());
    await ao("open", file);
    const lines = guide(file).split("\n");
    const at = lines.findIndex((l) => l.startsWith("7 slides of "));
    expect(lines[at + 1]).toBe(
      '`ao new "<new>.pptx" --like "Bridge.pptx"` makes a deck about something else in this one\'s look: its kinds of slide and its cards, none of its words.',
    );
  });
});
