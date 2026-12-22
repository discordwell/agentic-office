// A slide given a layout that has no place for one of its pieces takes the layout: the piece stays where it stood with
// the look it had, the receipt names it, and the slide's other lines are written. A layout's name is read whatever its
// capitals.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { partOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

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
  it("takes the layout, keeps the piece as it was and writes the slide's other lines", async () => {
    const file = await whelks();
    const before = contentIn(readFileSync(slidePath(file, 2), "utf8"));
    expect(before).toHaveLength(3);
    relaid(file, "Title Only");
    edit(file, 2, /Whelks landed/u, (l) => l.replace("spring", "autumn"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain('layout "Title and Content" → "Title Only"');
    expect(s.text).toMatch(/\{\w+\} content stays where it stood, with the look it had: this layout has no place for it/u);
    const now = await reread(file, 2);
    expect(now).toContain('layout "Title Only"');
    expect(now).toContain("Whelks landed in autumn");
    expect(contentIn(now)).toEqual(before);
    // The mark PowerPoint gives a placeholder its layout has none for, and a box of its own.
    expect(partOf(file, "ppt/slides/slide2.xml")).toMatch(/<p:ph[^>]*idx="4294967295"[^>]*\/>[\s\S]*?<a:off /u);
  });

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
