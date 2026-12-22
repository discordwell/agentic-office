// The alt text of a new picture that a save does not take stays under that picture's line in the folder, and goes to no
// other: the picture above it keeps its own, in the folder and in the file, however often the slide is saved.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

it("keeps a refused picture's alt text under its own line, save after save", async () => {
  const file = written("Fell.pptx", smallDeck("Fell", [{ layout: "Title Only", pieces: [titleOf("The fell in snow")] }]));
  writeFileSync(join(dirname(file), "cairn.png"), framedSquarePng(80, 20, 60));
  await ao("open", file);
  pieceAdded(file, 1, "picture · x 1.00 y 2.00 w 2.00 h 2.00: cairn.png\n  alt: The cairn on the top");
  await ao("save", file);
  pieceAdded(file, 1, "picture · x 5.00 y 2.00 w 2.00 h 2.00: beck.png\n  alt: The beck under ice");
  for (const words of ["The fell in deep snow", "The fell in late snow"]) {
    edit(file, 1, /The fell in /u, (l) => l.replace(/The fell in .*$/u, words));
    expect((await ao("save", file)).text).toMatch(/there is no file "beck\.png"/u);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/ {2}alt: The cairn on the top\n[^]*picture · x 5\.00 [^\n]*beck\.png\n {2}alt: The beck under ice\n/u);
    expect(deckPart(file, "/ppt/slides/slide1.xml")).not.toContain("The beck under ice");
  }
});
