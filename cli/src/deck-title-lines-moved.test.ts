// The lines of a title move as a box's do: they trade places, one goes to a box on the slide and takes that box's look,
// and a title whose only line went is written with the line typed in its place, or stands empty with its ⚑.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const TWO = ["title:", "  Boats by quay", "  and by season"];
const ONE = ["title:", "  Boats by quay"];
const BOX = ["text box · x 1.00 y 2.00 w 6.00 h 1.20:", "  Ropes", "  Sails"];

/** The deck with `title` and a box on slide 2, its file saved after `edit`, whose lines are the slide's. */
async function saved(title: readonly string[], edit: (ls: string[]) => string[]): Promise<{ file: string; words: string[][]; text: string }> {
  const { file } = await newDeck(['# slide · layout "Title Only"', ...title, ...BOX].join("\n"));
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  const bodies = [...slideXml(file, 2).matchAll(/<p:txBody>.*?<\/p:txBody>/gsu)].map(([b]) => [...b.matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1] ?? ""));
  return { file, words: bodies.filter((b) => b.join("") !== "2"), text: readFileSync(path, "utf8") };
}

/** The lines with the one of `words` taken out and put right under the one of `under`. */
const moved = (words: string, under: string) => (ls: string[]): string[] => {
  const line = ls.find((l) => l.endsWith(` ${words}`)) ?? "";
  return ls.filter((l) => l !== line).flatMap((l) => (l.endsWith(` ${under}`) ? [l, line] : [l]));
};

it("trade places", async () => {
  const { words } = await saved(TWO, moved("Boats by quay", "and by season"));
  expect(words).toEqual([["and by season", "Boats by quay"], ["Ropes", "Sails"]]);
});

it("go to a box, in its look", async () => {
  const { file, words } = await saved(TWO, moved("and by season", "Ropes"));
  expect(words).toEqual([["Boats by quay"], ["Ropes", "and by season", "Sails"]]);
  const runs = [...slideXml(file, 2).matchAll(/<a:r>(.*?)<a:t>([^<]*)</gsu)];
  const lookOf = (said: string): string | undefined => runs.find((r) => r[2] === said)?.[1]?.replace(/ lang="[^"]*"/u, "").replace("<a:rPr/>", "");
  expect(lookOf("and by season")).toBe(lookOf("Ropes"));
});

it("leave the title to a line typed in it", async () => {
  const { words } = await saved(ONE, (ls) => moved("Boats by quay", "Ropes")(ls).flatMap((l) => (/^\{\w+\} title · /u.test(l) ? [l, "  Ships and seasons"] : [l])));
  expect(words).toEqual([["Ships and seasons"], ["Ropes", "Boats by quay", "Sails"]]);
});

it("leave a title with none empty, which the folder says", async () => {
  const { words, text } = await saved(ONE, moved("Boats by quay", "Sails"));
  expect(words.filter((w) => w.length > 0)).toEqual([["Ropes", "Sails", "Boats by quay"]]);
  expect(text).toMatch(/ title · [^\n]*\n {2}⚑ empty placeholder/u);
});
