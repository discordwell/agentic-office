// On a new slide what is typed is written, or said: a word set in italics leaves its title bold where the deck's
// titles are; a line refused for its form keeps its name in the folder; and a new table's line that names a table style
// it does not get is told which it has.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** What stands for the cover's layout in a slide's lines. */
const COVER = "the cover's layout";

/** A deck with a slide of bold titles, and what a save says of one more slide typed so. */
async function added(...lines: readonly string[]): Promise<{ file: string; text: string; exit: number }> {
  const { file } = await newDeck('# slide · layout "Title Only"\ntitle: Medlar trees');
  // The layout with a subtitle is the cover's.
  const cover = /layout "[^"]+"/u.exec(readFileSync(slidePath(file, 1), "utf8"))?.[0] ?? "";
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), `${lines.join("\n").replace(COVER, cover)}\n`);
  return { file, ...(await ao("save", file)) };
}

describe("a title typed with a word in italics", () => {
  it("is bold as the deck's titles are, and brings no ⚑", async () => {
    const s = await added('# slide · layout "Title Only"', "title: Read *this* page");
    expect(s.exit, s.text).toBe(0);
    const xml = slideXml(s.file, 3);
    expect(xml).toMatch(/<a:rPr [^>]*i="1"[^>]*\/><a:t>this</u);
    expect(xml).not.toContain('b="0"');
    expect(s.text).not.toContain("not bold");
    expect(readFileSync(slidePath(s.file, 3), "utf8")).toContain("Read *this* page");
  });

  it("is bold too where every word is in italics", async () => {
    const s = await added('# slide · layout "Title Only"', "title: *Quinces keep*");
    expect(slideXml(s.file, 3)).not.toContain('b="0"');
  });
});

describe("a subtitle typed as pieces", () => {
  it("keeps its name in the folder, so its words can be typed there", async () => {
    const s = await added(`# slide · ${COVER}`, "title: Who came", "subtitle: pieces", "  one", "  two");
    expect(s.text).toContain("a subtitle holds words alone");
    expect(readFileSync(slidePath(s.file, 3), "utf8")).toContain("\nsubtitle: pieces\n");
    // The line set right is written where it stands.
    edit(s.file, 3, /^subtitle: pieces$/u, () => "subtitle: Two rowers");
    const path = slidePath(s.file, 3);
    writeFileSync(path, readFileSync(path, "utf8").replace("\n  one\n  two\n", "\n"));
    const again = await ao("save", s.file);
    expect(again.exit, again.text).toBe(0);
    expect(slideXml(s.file, 3)).toContain("Two rowers");
  });
});

describe("a new table's line that names a table style", () => {
  const table = (style: string): readonly string[] => [
    '# slide · layout "Title Only"',
    "title: Who came",
    `table · x 1.00 y 2.00 w 6.00 h 2.00 · ${style}`,
    "  | Name | Oars |",
    "  | Hazel | 4 |",
  ];

  it("is told the style the table has, where it is another", async () => {
    const s = await added(...table('table style "Fancy"'));
    const [shown = "none"] = /table style "[^"]+"/u.exec(readFileSync(slidePath(s.file, 3), "utf8")) ?? [];
    expect(shown).not.toContain("Fancy");
    const said = s.text.split("\n").find((l) => l.includes('table style "Fancy"')) ?? "no word of it";
    expect(said).toContain("slides/02a.md line 3");
    expect(said).toContain(shown);
  });

  it("is told nothing where the table has it", async () => {
    const first = await added(...table('table style "Fancy"'));
    const [shown = "none"] = /table style "[^"]+"/u.exec(readFileSync(slidePath(first.file, 3), "utf8")) ?? [];
    const s = await added(...table(shown));
    expect(s.text).not.toContain("a new table takes the look");
  });
});
