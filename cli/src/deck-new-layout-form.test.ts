// Cards, a table or a chart typed for a placeholder of the layout a slide takes in the same save: one save gives the
// slide its new layout and builds them there, in place of what the slide held in that place or beside it; lines that
// build nothing are named, and what they were to replace stays.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const CARDS =
  "content: pieces · row\n  - icon: home\n    heading: Mend the shed\n    text: Two people, one Saturday\n" +
  "  - icon: users\n    heading: Dig the beds\n    text: Everybody, all of March\n";
const TABLE = "content: table\n  | Job | Who |\n  | Mend the shed | Oda |\n  | Dig the beds | Piet |\n";

/** Slide 2 with the layout "Title and Content" and these lines in place of all it holds under its title; then a save. */
async function relaid(file: string, lines: string): Promise<{ readonly exit: number; readonly text: string }> {
  const path = slidePath(file, 2);
  const typed = readFileSync(path, "utf8")
    .replace(/layout "[^"]*"/u, 'layout "Title and Content"')
    .replace(/^\{\w+\} (?:content|takeaway|subtitle|kicker) .*?(?=^\{|^notes)/gmsu, "")
    .replace(/^notes/mu, `${lines}notes`);
  writeFileSync(path, typed);
  return ao("save", file);
}

const FROM = {
  "Section Header": 'title: Jobs before spring\ntext: Who does what',
  "Title Only": "title: Jobs before spring",
  "Big Number": "title: Jobs before spring\ncontent:\n  71%\ntakeaway: of all beds are dug over",
};

describe.each(Object.entries(FROM))("on a slide of %s", (layout, words) => {
  it.each([
    ["cards", CARDS, 'group "Pieces" ·'],
    ["a table", TABLE, "content · table \\d"],
  ])("builds %s in the new layout's place in one save", async (_, lines, piece) => {
    const { file } = await newDeck(`# slide · layout "${layout}"\n${words}\n`);
    const { exit, text } = await relaid(file, lines);
    const now = readFileSync(slidePath(file, 2), "utf8");
    expect({
      exit,
      refused: text.includes("ot written"),
      head: now.split("\n")[0]?.includes('layout "Title and Content"'),
      built: new RegExp(`^\\{\\w+\\} ${piece}`, "mu").test(now),
      empty: now.includes("empty placeholder"),
      old: /Who does what|71%|dug over/u.test(now),
    }).toEqual({ exit: 0, refused: false, head: true, built: true, empty: false, old: false });
  });
});

it("keeps what the slide held where the cards typed in its place cannot be built", async () => {
  const { file } = await newDeck(`# slide · layout "Section Header"\n${FROM["Section Header"]}\n`);
  const { exit, text } = await relaid(file, CARDS.replace("heading: Mend", "when: Mend"));
  expect(exit).toBe(1);
  expect(text).toMatch(/line \d+: not written: /u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain("Who does what");
});
