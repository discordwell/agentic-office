// The layouts of a new deck in the look of one drawn by hand name each text by what it is there: a cover's second text is
// its subtitle however high its box is, and a place whose words the other deck draws with no bullet says so.
import { afterAll, expect, test } from "vitest";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { drawnDeck } from "./testing/drawn-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";

afterAll(removeCopies);

const EMU = 914_400;
const cy = (inches: number): string => `cy="${Math.round(inches * EMU)}"`;
/** The hand-drawn deck with its `n`th slide's markup changed. */
const changed = (n: number, edit: (xml: string) => string): Uint8Array =>
  partsRewritten(drawnDeck(), (d) => d.slides.slice(n - 1, n).map((s) => s.part), edit);

async function made(name: string, from: Uint8Array): Promise<{ readonly file: string; readonly layouts: string }> {
  const file = freeFile(`${name}.pptx`);
  expect(await ao("new", file, "--like", written(`${name} old.pptx`, from))).toMatchObject({ exit: 0 });
  return { file, layouts: readFileSync(join(`${file}.ao`, "theme.md"), "utf8") };
}

test("a cover's second text in a high box is the subtitle of the new deck's cover", async () => {
  const { file, layouts } = await made("Hives", changed(1, (xml) => xml.replace(cy(0.7), cy(1.9))));
  expect(layouts).toMatch(/^- "Title slide": title, subtitle$/mu);
  writeFileSync(join(`${file}.ao`, "slides", "01.md"), '# slide · layout "Title slide"\ntitle: Nine hives by June\nsubtitle: The plan for spring\n');
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
});

test("a place whose words have no bullet says so, and one that draws them does not", async () => {
  const bulleted = await made("Combs", drawnDeck());
  expect(bulleted.layouts).toMatch(/^- "Title and text": title, content$/mu);
  const plain = await made("Wax", changed(2, (xml) => xml.replace(/<a:buChar char="•"\/>/gu, "")));
  expect(plain.layouts).toMatch(/^- "Title and text": title, content · no bullets in its content$/mu);
});
