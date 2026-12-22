// A line moved under its anchor to another box is written with the bullet its line has: among lines that draw none it
// keeps its own, hung as a bullet typed there is, and in a title it draws none. One without a bullet that joins a list of
// bullets is drawn as they are, and the receipt says so.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title:",
  "  Baskets",
  "content:",
  "  Soak",
  "  Peel",
  "  Weave",
  "text box · x 7.00 y 4.00 w 5.00 h 0.90:",
  "  Willow first",
  "  Hazel next",
].join("\n");

/** The line of `words` put right under the one of `under`, saved; the slide's file then, and the receipt. */
async function moved(words: string, under: string, as = (line: string): string => line): Promise<{ file: string; text: string; said: string }> {
  const { file } = await newDeck(SLIDE);
  const path = slidePath(file, 2);
  const ls = readFileSync(path, "utf8").split("\n");
  const line = ls.find((l) => l.endsWith(words)) ?? "";
  writeFileSync(path, ls.filter((l) => l !== line).flatMap((l) => (l.endsWith(under) ? [l, as(line)] : [l])).join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return { file, text: readFileSync(path, "utf8"), said: s.text };
}
const paraOf = (file: string, words: string): string => [...slideXml(file, 2).matchAll(/<a:p>(?:(?!<\/a:p>).)*<\/a:p>/gsu)].map(([p]) => p).find((p) => p.includes(`>${words}<`)) ?? "";

it("keeps its bullet among lines that have none", async () => {
  const { file, text } = await moved("• Peel", "Willow first");
  expect(text).toMatch(/\} Willow first\n {2}\{\w+\} • Peel\n {2}\{\w+\} Hazel next\n/u);
  expect(paraOf(file, "Peel")).toMatch(/<a:pPr marL="\d+" indent="-\d+"><a:buChar char="•"\/>/u);
});

it("draws none where its bullet was taken off as it was moved", async () => {
  const { text } = await moved("• Peel", "Willow first", (l) => l.replace("• ", ""));
  expect(text).toMatch(/\} Willow first\n {2}\{\w+\} Peel\n/u);
});

it("draws none in a title", async () => {
  const { text } = await moved("• Peel", "Baskets");
  expect(text).toMatch(/\} Baskets\n {2}\{\w+\} Peel\n/u);
});

it("is drawn as the bullets it joins, and the receipt says so", async () => {
  const { text, said } = await moved("Willow first", "• Peel");
  expect(text).toMatch(/• Peel\n {2}\{\w+\} • Willow first\n/u);
  expect(said).toMatch(/\{\w+\} moved after \{\w+\}, with a bullet as the lines there have$/mu);
});
