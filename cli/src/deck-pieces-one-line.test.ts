// A composed piece whose keys stand on one line, `- stat: 47 / text: leaks / icon: droplets`, is the piece that the same
// keys on lines of their own give, and none of its keys is drawn as words. Words with a slash or a dot in them stay one.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** What the slide of a new deck draws whose content is these items, its ids left out. */
async function slideOf(name: string, items: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), ['# slide · layout "Title and Content"', "title: The glasshouse", "content: pieces · row", ...items, ""].join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return deckPart(file, "ppt/slides/slide2.xml").replaceAll(/ (?:id|name|val)="[^"]*"/gu, "");
}
const wordsIn = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");

const APART = ["- stat: 47", "  text: panes cracked since March", "  icon: droplets", "- heading: Putty / lead", "  text: 9 m · by hand", "  icon: wrench"];

describe("a piece's keys on one line", () => {
  for (const mark of ["/", "·", "|"])
    it(`with ${mark} between them are its keys`, async () => {
      const together = [`- stat: 47 ${mark} text: panes cracked since March ${mark} icon: droplets`, `- heading: Putty / lead ${mark} text: 9 m · by hand`, "  icon: wrench"];
      const xml = await slideOf("Together.pptx", together);
      expect(wordsIn(xml)).toEqual(expect.arrayContaining(["47", "panes cracked since March", "Putty / lead", "9 m · by hand"]));
      expect(xml).toBe(await slideOf("Apart.pptx", APART));
    });
});
