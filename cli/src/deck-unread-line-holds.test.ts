// A piece or a paragraph whose line is still in the slide's file, but where none is read, two spaces in under no piece,
// joined to the end of the line above or behind a dash, stays in the deck: the line is refused, and nothing is deleted,
// the piece a line of words is of neither, where its own line is gone.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Hedges",
  "content:",
  "  - Cut in March",
  "  - Rake the lane",
  "text box · x 1.00 y 6.20 w 5.00 h 0.50: Bring the shears",
  "rectangle · x 8.00 y 6.00 w 2.00 h 0.50 · fill accent1: Gate",
].join("\n");
const WORDS = ["Hedges", "Cut in March", "Rake the lane", "Bring the shears", "Gate"];

it.each<[string, (text: string) => string]>([
  ["the title's line two spaces in", (t) => t.replace(/^(?=\{\w+\} title)/mu, "  ")],
  ["every line of the slide two spaces in", (t) => t.replace(/^(?=[^#\n])/gmu, "  ")],
  ["the line of the title's words, its own taken out", (t) => t.replace(/^\{\w+\} title.*\n/mu, "")],
  ["a rectangle's line joined to the one above", (t) => t.replace(/\n(?=\{\w+\} rectangle)/u, " ")],
  ["a rectangle's line behind a dash", (t) => t.replace(/^(?=\{\w+\} rectangle)/mu, "- ")],
  ["a bullet's line joined to the one above", (t) => t.replace(/\n(?= *\{\w+\} \S+ Rake)/u, "")],
  ["a bullet's line joined to its box's", (t) => t.replace(/\n(?= *\{\w+\} \S+ Cut)/u, "")],
])("keeps what stands on %s", async (_, broken) => {
  const { file } = await newDeck(SLIDE);
  const path = slidePath(file, 2);
  const typed = broken(readFileSync(path, "utf8"));
  writeFileSync(path, typed);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(1);
  expect(s.text).toMatch(/line.* not written/iu);
  expect(WORDS.filter((w) => !slideXml(file, 2).includes(w))).toEqual([]);
});
