// The numbers and bullets of a list in a colour of their own, their master's, that is too close to what is behind them:
// deck.md names them with the words that are hard to read, a number by the words' measure and a bullet where it all but
// vanishes. Marks that read, or that take their words' colour, are not named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, ...lines: string[]): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

/** What deck.md says of faint words in a deck of a numbered list and a bulleted one, their marks in `colour`. */
async function saidOf(colour: string): Promise<string> {
  const { file } = await newDeck(
    slide("The order of loading", "1. Load the shelves", "2. Close the door"),
    slide("What to bring", "• Gloves", "• An apron"),
  );
  await ao("close", file);
  const master = "/ppt/slideMasters/slideMaster1.xml" as PartName;
  const marked = partsRewritten(new Uint8Array(readFileSync(file)), () => [master], (xml) =>
    xml.replace(/<a:buClr>.*?<\/a:buClr>/gu, colour),
  );
  writeFileSync(file, marked);
  await ao("open", file);
  return readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").find((l) => l.startsWith("Words hard to read")) ?? "";
}

const own = (hex: string): string => `<a:buClr><a:srgbClr val="${hex}"/></a:buClr>`;

it("names marks that vanish, and no more than the numbers of those that are only faint", async () => {
  expect(await saidOf(own("F0F0F0"))).toMatch(/list numbers F0F0F0 on FFFFFF \(1\.1 to 1\) on slide 2; list bullets F0F0F0 on FFFFFF \(1\.1 to 1\) on slide 3/u);
  const faint = await saidOf(own("A0A0A0"));
  expect(faint).toContain("list numbers A0A0A0 on FFFFFF (2.6 to 1) on slide 2");
  expect(faint).not.toContain("bullets");
});

it("names none that read, or that take their words' colour", async () => {
  expect(await saidOf(own("1F5C8A"))).toBe("");
  expect(await saidOf("<a:buClrTx/>")).toBe("");
});
