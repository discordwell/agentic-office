// A card copied to another slide by its lines and a shape typed under it there are written by one save: the shape is a
// copy of the card, which is on the slide only once the save has copied it. Nothing is named as not written.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const text = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

/** A deck with two cards on slide 2, and slide 3 with the lines of the first of them and `typed` under them. */
async function typedUnder(...typed: readonly string[]): Promise<{ file: string; exit: number; text: string }> {
  const { file } = await newDeck(
    '# slide · layout "Title Only"\ntitle: Three jobs\npieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled',
    '# slide · layout "Title Only"\ntitle: More jobs',
  );
  const lines = text(file, 2).split("\n");
  const at = lines.findIndex((l) => l.includes("} rounded rectangle"));
  const card = lines.slice(at, lines.findIndex((l, i) => i > at && !l.startsWith("    "))).map((l) => l.slice(2));
  writeFileSync(slidePath(file, 3), text(file, 3).replace(/^notes /mu, () => `${[...card, ...typed].join("\n")}\nnotes `));
  return { file, ...(await ao("save", file)) };
}

const BOX = "x 7.00 y 2.77 w 4.00 h 2.10";

describe("a shape typed under a card copied to its slide in the same save", () => {
  it("is written as a copy of the card, with its words on its line", async () => {
    const s = await typedUnder(`rounded rectangle · ${BOX}: Jars labelled`);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toContain("ot written");
    expect(slideXml(s.file, 3)).toContain("Jars labelled");
    expect(slideXml(s.file, 3)).toContain("Jars washed");
    expect((await ao("save", s.file)).text).toMatch(/^Nothing to save/u);
  });

  it("is written with its words on lines of their own", async () => {
    const s = await typedUnder(`rounded rectangle · ${BOX}:`, "  **Label**", "  Jars labelled");
    expect(s.exit, s.text).toBe(0);
    expect(text(s.file, 3)).toMatch(/\{[a-z0-9]+\} \*{0,2}Label\*{0,2}\n {2}\{[a-z0-9]+\} Jars labelled/u);
  });

  it("is written with more lines than the card holds, each in the look of the card's last", async () => {
    const s = await typedUnder(`rounded rectangle · ${BOX}:`, "  Label", "  Date", "  Shelve", "  Count");
    expect(s.exit, s.text).toBe(0);
    expect(text(s.file, 3).match(/^ {2}\{[a-z0-9]+\} \*{0,2}(?:Label|Date|Shelve|Count)\*{0,2}$/gmu)).toHaveLength(4);
  });

  it("is named once, with what to write, where its line asks what no save gives a shape", async () => {
    const s = await typedUnder(`rounded rectangle · ${BOX} · letter spacing 2 pt: Jars labelled`);
    expect(s.exit).toBe(1);
    expect(s.text.split("\n").filter((l) => l.includes("not written: "))).toHaveLength(1);
    expect(s.text).toContain('"letter spacing 2 pt" is no fact of its line; drop it');
  });
});
