// In a deck most of whose lists are numbered, a new slide's lines typed with a bullet, or a dash, are bullets, and no
// ⚑ says that they depart from the numbers: what one slide counts says nothing of another's list.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, lines: readonly string[], layout = "Title and Content"): string =>
  [`# slide · layout "${layout}"`, `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");
const COUNTED = [
  slide("The order of loading", ["1. Load the shelves", "2. Close the door", "3. Light the burner"]),
  slide("The order of cooling", ["1. Wait a day", "2. Open the door", "3. Take out the pots"]),
  slide("The order of sale", ["1. Price the pots", "2. Lay the table"]),
];
const numbers = (file: string, n: number): number => [...slideXml(file, n).matchAll(/<a:buAutoNum/gu)].length;

describe("a new slide's bullets in a deck of numbered lists", () => {
  it.each([
    ["•", "Title and Content"],
    ["-", "Title and Content"],
    ["•", "Section Header"],
  ])("typed with %s on the %s layout are bullets, with no ⚑", async (mark, layout) => {
    const { file } = await newDeck(...COUNTED, slide("What to bring", [`${mark} Gloves`, `${mark} An apron`], layout));
    expect(numbers(file, 2)).toBe(3);
    expect(numbers(file, 5)).toBe(0);
    const text = readFileSync(slidePath(file, 5), "utf8");
    expect(text.match(/^ {2}\{\w+\} • (?:Gloves|An apron)$/gmu)).toHaveLength(2);
    expect(text).not.toContain("bullet where");
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toContain("where the deck");
  });
});
