// A card whose paragraphs have bullets of their own is copied by a new line of its kind like any other: the copy's
// paragraphs keep each its bullet, and the folder names them.
import { box, type GPara, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const plain = (text: string): GPara => ({ runs: [{ text, size: 18 }] });
const listed = (text: string): GPara => ({ ...plain(text), bullet: { char: "•" } });

const card = (paras: readonly GPara[]): GPiece => ({
  kind: "shape",
  name: "Card 2",
  geom: "roundRect",
  fill: { slot: "lt2" },
  box: box(1, 2, 3.6, 1.8),
  body: { paras },
});

/** A slide with one card of `paras`, and a new card of `lines` under its line: the save's answer and the new card. */
async function copiedCard(paras: readonly GPara[], lines: readonly string[]) {
  const pieces = [titleOf("Two dyes"), card(paras)];
  const file = written("dyes.pptx", smallDeck("Two dyes", [{ layout: "Title Only", pieces }]));
  expect((await ao("open", file)).exit).toBe(0);
  pieceAdded(file, 1, ["rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80", ...lines.map((l) => `  ${l}`)].join("\n"));
  const { exit, text } = await ao("save", file);
  const slide = await reread(file, 1);
  const made = /rounded rectangle · x 6\.00 .*\n((?: {2}.*\n)*)/u.exec(slide)?.[1] ?? "";
  return { exit, text, lines: made.trimEnd().split("\n").map((l) => l.replace(/^ *\{\w+\} /u, "")) };
}

describe("a new line copies a card", () => {
  it("whose second paragraph has a bullet", async () => {
    const { exit, text, lines } = await copiedCard(
      [plain("Dyed red"), listed("Spun forty bobbins")],
      ["Dyed blue", "• Spun sixty bobbins"],
    );
    expect(text).not.toMatch(/no anchor for/u);
    expect(lines).toEqual(["Dyed blue", "• Spun sixty bobbins"]);
    expect(exit).toBe(0);
  });

  it("with two runs of bullets", async () => {
    const { exit, lines } = await copiedCard(
      [listed("Madder"), plain("then"), listed("Two dips"), listed("Dry by noon")],
      ["• Bisque", "then", "• Four dips", "• Dry by dusk"],
    );
    expect(lines).toEqual(["• Bisque", "then", "• Four dips", "• Dry by dusk"]);
    expect(exit).toBe(0);
  });
});
