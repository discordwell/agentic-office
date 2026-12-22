// Words set to a side by their line, `right-aligned`, where the deck's others stand on another: the save writes what
// was asked for and its line says what the deck has there, with no ⚑ to answer; a size asked for keeps its ⚑.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, look = ""): string => `# slide · layout "Title Only"\ntitle${look}: ${title}\n`;

/** What a save says of slide 2's title given `fact`, in a deck of four slides. */
async function given(fact: string): Promise<string> {
  const { file } = await newDeck(...["Wash", "Rinse", "Fill", "Seal"].map((t) => slide(t)));
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(\{\w+\} title · .*)$/mu, `$1 · ${fact}`));
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  return save.text;
}

it.each([
  ["right-aligned", "words right-aligned"],
  ["centered", "words centered"],
])("says of a title set %s what the deck's titles are, and asks nothing", async (fact, words) => {
  const said = await given(fact);
  expect(said).toMatch(new RegExp(`\\} ${words}, where the deck's titles are left-aligned$`, "mu"));
  expect(said).not.toContain("⚑");
});

it("does so for a new slide's title typed with its side", async () => {
  const { file } = await newDeck(...["Wash", "Rinse", "Fill"].map((t) => slide(t)));
  writeFileSync(slidePath(file, 2).replace(/02-[^/]*$/u, "02a.md"), slide("Seal", " · right-aligned"));
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  expect(save.text).toMatch(/right-aligned, where the deck's titles are left-aligned/u);
  expect(save.text).not.toMatch(/⚑ right-aligned/u);
});

it("keeps the ⚑ on a title set in another size", async () => {
  expect(await given("text 24 pt")).toMatch(/New ⚑[^]*⚑ 24 pt where the deck's titles are/u);
});
