// A new piece's line written with facts its add takes none of: the save that makes the piece writes them too, and a
// line of it the save cannot write stays the piece's own, under its anchor, so no later save makes the piece again.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck with one "Title Only" slide after its cover, saved; that slide is slide 2. */
async function deckWith(title: string): Promise<string> {
  const file = written("Kelp rafts.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "Title Only"\ntitle: ${title}\n`,
  );
  await ao("save", file);
  return file;
}

const linesWith = (file: string, n: number, words: string): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => l.includes(words));

const head = (text: string): string => text.split("\n")[0] ?? "";

describe("a new text box with a text size on its line", () => {
  it("is made once, at that size, by the save that makes it", async () => {
    const file = await deckWith("Rafts at Lowmere");
    const words = "Every raft is roped by Friday.";
    pieceAdded(file, 2, `text box · x 0.80 y 5.10 w 11.50 h 0.80 · text 22 pt: ${words}`);
    const first = await ao("save", file);
    const second = await ao("save", file);
    const third = await ao("save", file);
    const lines = linesWith(file, 2, words);
    expect({
      first: head(first.text),
      notWritten: first.text.includes("Not written"),
      second: head(second.text),
      third: head(third.text),
      boxes: lines.length,
      size: lines.map((l) => / · text 22 pt\b/u.test(l)),
    }).toEqual({
      first: "Saved Kelp rafts.pptx: 2 changes written.",
      notWritten: false,
      second: expect.stringMatching(/^Nothing to save\b/u),
      third: expect.stringMatching(/^Nothing to save\b/u),
      boxes: 1,
      size: [true],
    });
  });

  it("whose size the save cannot read is made once, its line then that box's own", async () => {
    const file = await deckWith("Rafts at Lowmere");
    const words = "Nets go out at dawn.";
    pieceAdded(file, 2, `text box · x 0.80 y 5.10 w 11.50 h 0.80 · text 22 px: ${words}`);
    const first = await ao("save", file);
    const kept = linesWith(file, 2, words);
    const second = await ao("save", file);
    expect({
      first: head(first.text),
      kept: kept.map((l) => /^\{[a-z0-9]+\} text box · .* · text 22 px: /u.test(l)),
      second: head(second.text),
      boxes: linesWith(file, 2, words).length,
    }).toEqual({
      first: "Saved Kelp rafts.pptx: 1 change written, 1 not.",
      kept: [true],
      second: "Not saved: no line of the folder was written to Kelp rafts.pptx.",
      boxes: 1,
    });
  });
});
