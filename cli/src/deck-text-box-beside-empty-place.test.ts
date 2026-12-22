// A new text box on a slide whose title or content is still empty: the save adds it where its line says, and leaves the
// empty place as it was, with its ⚑.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const words = (file: string): string[] =>
  [...deckPart(file, "/ppt/slides/slide1.xml").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "").filter((x) => x !== "");

it.each([
  ["title", "Title Only", [titleOf(""), boxOf("TextBox 2", 3, "By the wall")], ["By the wall"]],
  ["content", "Title and Content", [titleOf("Beds"), contentOf([""])], ["Beds"]],
] as const)("is added beside an empty %s", async (place, layout, pieces, had) => {
  const file = written("Beds.pptx", smallDeck("Beds", [{ layout, pieces: [...pieces] }]));
  expect((await ao("open", file)).exit).toBe(0);
  pieceAdded(file, 1, "text box · x 1.00 y 5.00 w 6.00 h 0.50: Count them in spring");
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toMatch(/a text box added: "Count them in spring"/u);
  expect(words(file)).toEqual([...had, "Count them in spring"]);
  const now = readFileSync(slidePath(file, 1), "utf8");
  expect(now).toMatch(/\} text box · x 1\.00 y 5\.00 w 6\.00 h 0\.50 [^\n]*: Count them in spring$/mu);
  expect(now).toMatch(new RegExp(`\\} ${place} · [^\\n]*\\n {2}⚑ empty placeholder`, "u"));
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
