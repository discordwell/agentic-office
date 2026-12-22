// The words of a title's or a note's one paragraph taken out, its line and anchor left: the title and the notes are then
// empty, as the lines say, and the folder shows them so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

it.each([
  ["", "with nothing after the anchor"],
  [" ", "with a space after the anchor"],
])("empties a title and a note whose words are taken out of their line%s", async (left, _) => {
  const file = written("Hedges.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), '# slide · layout "Title Only"\ntitle: Hedges\ntext box · x 1.00 y 2.00 w 5.00 h 1.00: Cut in March\nnotes: Bring the shears.\n');
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, /\} Hedges$/u, (l) => l.replace(/ Hedges$/u, left));
  edit(file, 2, /\} Bring the shears\.$/u, (l) => l.replace(/ Bring the shears\.$/u, left));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("Cut in March");
  expect(deckPart(file, "/ppt/slides/slide2.xml")).not.toContain("Hedges");
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/Hedges|shears/u);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
