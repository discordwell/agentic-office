// A new text box with no size typed takes the deck's text size where its text boxes have one; the size of a poster line
// that one box has, or one far larger than the deck's words, is no such size.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const poster = (text: string): GPiece => ({
  kind: "shape",
  name: "TextBox 7",
  textBox: true,
  box: box(1, 2, 10, 2),
  body: { paras: [{ runs: [{ text, size: 110, color: { rgb: "B03A2E" } }] }] },
});

/** Slide 3 of a deck whose first `n` slides have a poster line, with `line` added: the new words' size in points. */
async function sizeOf(n: number, line: string): Promise<number> {
  const slides = ["1914", "1921", "1937"].map((year, i) => ({ layout: "Title Only" as const, pieces: [titleOf(`Quay ${i + 1}`), ...(i < n ? [poster(year)] : [])] }));
  const file = written("Quays.pptx", smallDeck("Quays", slides));
  await ao("open", file);
  const path = slidePath(file, 3);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes/mu, `${line}\nnotes`));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  const run = /<a:rPr([^>]*)>(?:(?!<a:t>).)*<a:t>Built of oak/su.exec(deckPart(file, "ppt/slides/slide3.xml"))?.[1] ?? "";
  return Number(/sz="(\d+)"/u.exec(run)?.[1] ?? 1800) / 100;
}

it.each([
  ["one slide", 1],
  ["three slides", 3],
])("a poster line's size on %s is not a new box's", async (_, n) => {
  expect(await sizeOf(n, "text box · x 0.92 y 6.10 w 6.00 h 0.40: Built of oak")).toBe(18);
});

it("a box as tall as the poster lines takes their size", async () => {
  expect(await sizeOf(3, "text box · x 0.92 y 4.20 w 11.00 h 2.10: Built of oak")).toBe(110);
});
