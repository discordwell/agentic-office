// A piece or a paragraph whose line is still in the slide's file, but where none is read, two spaces in under no piece,
// joined to the end of the line above or behind a dash, stays in the deck: the line is refused, and nothing is deleted,
// the piece a line of words is of neither, where its own line is gone, nor what stands under a new line that is refused.
// A chart's lines, which have no anchors, stay the chart's under another piece's line.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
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
  "table · x 7.00 y 3.00 w 5.00 h 1.00",
  "  | Lane | Yards |",
  "  | North | 40 |",
].join("\n");
const WORDS = ["Hedges", "Cut in March", "Rake the lane", "Bring the shears", "Gate", "Lane", "North"];

it.each<[string, (text: string) => string]>([
  ["the title's line two spaces in", (t) => t.replace(/^(?=\{\w+\} title)/mu, "  ")],
  ["every line of the slide two spaces in", (t) => t.replace(/^(?=[^#\n])/gmu, "  ")],
  ["the line of the title's words, its own taken out", (t) => t.replace(/^\{\w+\} title.*\n/mu, "")],
  ["a rectangle's line joined to the one above", (t) => t.replace(/\n(?=\{\w+\} rectangle)/u, " ")],
  ["a rectangle's line behind a dash", (t) => t.replace(/^(?=\{\w+\} rectangle)/mu, "- ")],
  ["a bullet's line joined to the one above", (t) => t.replace(/\n(?= *\{\w+\} \S+ Rake)/u, "")],
  ["a bullet's line joined to its box's", (t) => t.replace(/\n(?= *\{\w+\} \S+ Cut)/u, "")],
  ["the rows under a table's line that is no form a slide takes", (t) => t.replace(/^\{\w+\} table/mu, "Lanes")],
  ["the bullets under a line of no form a slide takes", (t) => t.replace(/^\{\w+\} content/mu, "Jobs")],
  ["a row moved under a new line with a fact it does not take", (t) => t.replace(/^( *\| \{\w+\} North.*)$/mu, "table · x 1.00 y 3.00 w 5.00 h 0.50 · Damsons\n$1")],
])("keeps what stands on %s", async (_, broken) => {
  const { file } = await newDeck(SLIDE);
  const path = slidePath(file, 2);
  const typed = broken(readFileSync(path, "utf8"));
  writeFileSync(path, typed);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(1);
  expect(s.text).toMatch(/line.* not written/iu);
  expect(WORDS.filter((w) => !slideXml(file, 2).includes(w))).toEqual([]);
  // The folder as that save left it asks no more.
  await ao("save", file);
  expect(WORDS.filter((w) => !slideXml(file, 2).includes(w))).toEqual([]);
});

it("keeps a chart's lines the chart's where a picture's line is put in among them", async () => {
  const chart = ["chart column · x 1.00 y 2.00 w 6.00 h 3.50", "  categories: May · June", '  series "Hazel": 3 · 5', '  series "Thorn": 2 · 4', "  alt: Yards cut"];
  const { file } = await newDeck(['# slide · layout "Title Only"', "title: Hedges", ...chart].join("\n"));
  const path = slidePath(file, 2);
  const typed = readFileSync(path, "utf8");
  writeFileSync(path, typed.replace(/^(?= *series "Thorn")/mu, "picture · x 8.00 y 2.00 w 3.00 h 2.00: lane.png\n"));
  const s = await ao("save", file);
  expect(readFileSync(path, "utf8"), s.text).toContain(typed.slice(typed.indexOf(" chart, "), typed.indexOf("  alt: Yards cut")));
});

it("keeps a row's first card whose own line is gone while its words stand under the row's group", async () => {
  const { file } = await newDeck(['# slide · layout "Title Only"', "title: Hedges", "pieces · row", "  - heading: Cut", "    text: By hand", "  - heading: Rake", "    text: By noon"].join("\n"));
  const path = slidePath(file, 2);
  const typed = readFileSync(path, "utf8");
  writeFileSync(path, typed.replace(/^ {2}\{\w+\} rounded.*\n(?= +\{\w+\} \*\*Cut)/mu, ""));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(1);
  expect(slideXml(file, 2), s.text).toContain("By hand");
});

it("keeps the words of a piece whose own line alone is deleted in it, and not in the title", async () => {
  const { file } = await newDeck(SLIDE);
  const was = await reread(file, 2);
  const path = slidePath(file, 2);
  const typed = readFileSync(path, "utf8").replace(/^\{\w+\} content.*\n/mu, "").replace("Rake the lane", "Rake the lane at dusk");
  writeFileSync(path, typed);
  const s = await ao("save", file);
  expect(await reread(file, 2)).toBe(was.replace("Rake the lane", "Rake the lane at dusk"));
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: the line of \{[a-z0-9]+\} content was taken out/mu);
  expect(s.exit).toBe(0);
});
