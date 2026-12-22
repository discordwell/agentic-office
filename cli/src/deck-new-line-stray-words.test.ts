// Words or a fact typed at the end of a new table's, chart's, picture's or pieces block's own line, which none of them
// takes: the line is refused by them, with where they go, and nothing is written, where they were dropped in silence. A
// chart's line that says its series stack makes a stacked chart. An alt text taken out is refused in the folder's words.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const PLAIN = '# slide · layout "Title Only"\ntitle: Kilns fired';
const BOX = "x 0.92 y 2.00 w 6.00 h 2.40";
const CHART = ["  categories: Bisque · Glaze", '  series "Small": 4 · 5', '  series "Large": 2 · 3', "  alt: Firings by kiln"];
const TABLE = ["  | Kiln | Firings |", "  | Small | 4 |"];
const PIECES = ["  - heading: Bisque", "    text: Four firings", "  - heading: Glaze", "    text: Five firings"];

/** The save of a deck whose second slide has these lines added, and that slide's file as the save leaves it. */
async function added(...lines: string[]): Promise<{ readonly said: string; readonly slide: string; readonly file: string }> {
  const { file } = await newDeck(PLAIN);
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes/mu, `${lines.join("\n")}\nnotes`));
  const said = (await ao("save", file)).text;
  return { said, slide: readFileSync(slidePath(file, 2), "utf8"), file };
}

/** The save of a new slide of a title and content with this content. */
async function filled(...lines: string[]): Promise<{ readonly said: string; readonly slide: string }> {
  const { file } = await newDeck(PLAIN);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    ['# slide · layout "Title and Content"', "title: Firings", ...lines, ""].join("\n"),
  );
  return { said: (await ao("save", file)).text, slide: readFileSync(slidePath(file, 2), "utf8") };
}

describe("a new line's words that it does not take", () => {
  it.each([
    ["pieces", `pieces · row · ${BOX} · Damsons`, PIECES],
    ["chart", `chart column · ${BOX} · Damsons`, CHART],
    ["table", `table · ${BOX} · Damsons`, TABLE],
    ["pieces, words after a colon", `pieces · row · ${BOX}: Damsons`, PIECES],
    ["chart, words after a colon", `chart column · ${BOX}: Damsons`, CHART],
    ["table, words after a colon", `table · ${BOX}: Damsons`, TABLE],
  ])("refuses a %s line by them, and keeps the line", async (_, line, under) => {
    const s = await added(line, ...under);
    expect(s.said).toMatch(/line \d+: not written: "Damsons".* is no (?:fact|part) .*(?:line|table)/u);
    expect(s.said).not.toContain("read back after the save");
    expect(s.slide).toContain(line);
  });

  it.each([
    ["pieces", "content: pieces · row · Damsons", PIECES],
    ["chart", "content: chart column · Damsons", CHART],
    ["table", "content: table · Damsons", TABLE],
  ])("refuses a new slide's %s by them", async (_, line, under) => {
    expect((await filled(line, ...under)).said).toMatch(/line \d+: not written: "Damsons" is no fact /u);
  });

  it("names a picture's, and a chart's text size with the line that sets it", async () => {
    const chart = await added(`chart column · ${BOX} · text 16 pt`, ...CHART);
    expect(chart.said).toMatch(/"text 16 pt" is no fact .*`text size: 16 pt`/u);
    const picture = await added(`picture · ${BOX} · Damsons: kiln.png`, "  alt: A kiln");
    expect(picture.said).toMatch(/"Damsons" is no fact a new picture's line takes/u);
  });
});

describe("a new chart's line that says its series stack", () => {
  it.each([
    [`chart stacked column · ${BOX}`, "stacked"],
    [`chart column · ${BOX} · 100% stacked`, "100% stacked"],
  ])("makes it so: %s", async (line, stack) => {
    const s = await added(line, ...CHART);
    expect(s.said).not.toContain("Not written");
    expect(s.slide).toMatch(new RegExp(`^  ${stack}$`, "mu"));
  });

  it("makes a new slide's so", async () => {
    expect((await filled("content: chart stacked bar", ...CHART)).slide).toMatch(/^ {2}stacked$/mu);
  });

  it("takes a line copied from a chart that stands, its title's words no fact of it", async () => {
    const line = `chart, clustered column, "Stacked · by kiln", 2 series × 2 categories · ${BOX}`;
    const s = await added(line, ...CHART);
    expect(s.said).toContain("a column chart added");
    expect(s.slide).not.toMatch(/^ {2}stacked$/mu);
  });
});

it("refuses an alt text taken out in the folder's words", async () => {
  const s = await added(`chart column · ${BOX}`, ...CHART);
  const path = slidePath(s.file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}alt: .*\n/mu, ""));
  const said = (await ao("save", s.file)).text;
  expect(said).toMatch(/keeps its alt text, "Firings by kiln": .*`alt:` line/u);
  expect(said).not.toMatch(/Send `alt`|"keep"/u);
  expect(readFileSync(path, "utf8")).toContain("  alt: Firings by kiln");
});

it.each([
  ["chart", `chart column · ${BOX}`, CHART],
  ["table", `table · ${BOX}`, [...TABLE, "  alt: Firings by kiln"]],
])("keeps a %s's emptied alt text line as its one line, and refuses it in the save after too", async (_, line, under) => {
  const { file } = await added(line, ...under);
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}alt: .*$/mu, "  alt: "));
  for (const save of [1, 2]) {
    expect((await ao("save", file)).text, `save ${save}`).toMatch(/keeps its alt text, "Firings by kiln"/u);
    expect(readFileSync(path, "utf8").match(/^ {2}alt:.*$/gmu), `save ${save}`).toEqual(["  alt: "]);
  }
});

it("says a deleted table stays since the pieces in its place are not written", async () => {
  const { file } = await newDeck(`${PLAIN}\ntable · ${BOX}\n${TABLE.join("\n")}`);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8").replace(/^\{\w+\} table[\s\S]*?(?=^\{|^notes)/mu, "");
  const pieces = [`pieces · row · ${BOX} · Damsons`, "  - heading: Kiln", "    text: Firings"].join("\n");
  writeFileSync(path, text.replace(/^notes/mu, `${pieces}\nnotes`));
  expect((await ao("save", file)).text).toContain("since the pieces written in its place are not written: it is back");
});
