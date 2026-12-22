// The note of a save's drawings on a slide's empty lower part is for a slide the save made or left emptier: one whose
// words alone it changed, and which stood as empty before, is left to its author.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { facedPages, type Faced } from "./testing/faced-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const LINES = ["Ropes coiled on the quay", "Lamps filled by the porter", "Ladders oiled twice", "Bells rung at noon"];
const TITLE = "The quay in spring";
const SLIDE = ['# slide · layout "Title and Content"', `title: ${TITLE}`, "content:", ...LINES.map((l) => `  • ${l}`)];

/** A deck another program left, whose second slide ends half way down, saved after `to` left it these words. */
async function savedAfter(shown: readonly string[], to: (text: string) => string): Promise<string> {
  const { file } = await newDeck(SLIDE.join("\n"));
  const old = written("Quay.pptx", readFileSync(file));
  expect((await ao("open", old)).exit).toBe(0);
  const path = slidePath(old, 2);
  writeFileSync(path, to(readFileSync(path, "utf8")));
  const drawn = shown.map((l): Faced => ["Carlito", l]);
  const { env } = cannedSoffice([facedPages([[["Carlito", "Untitled"]], drawn])]);
  const s = await runAo(["save", old], env);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toContain("The slides this save changed, as a viewer draws them");
  return s.text;
}
/** The receipt's lines that name the empty part: the drawing's note, or a ⚑, which stands in its place. */
const named = (text: string): string[] => text.split("\n").filter((l) => /lower \d+% (?:of the slide )?is empty/u.test(l));

describe("a standing slide whose lower half is empty", () => {
  it.each([
    ["its title is reworded", TITLE, "The quay in autumn"],
    ["a line of it is reworded", "Ladders oiled twice", "Ladders oiled in March"],
  ])("has no note on it when %s", async (_, from, to) => {
    const shown = [TITLE, ...LINES].map((l) => (l === from ? to : l));
    expect(named(await savedAfter(shown, (t) => t.replace(from, to)))).toEqual([]);
  });

  it("is named once when the save takes most of its lines out", async () => {
    const text = await savedAfter([TITLE, "Ropes coiled on the quay"], (t) => t.split("\n").filter((l) => !/Lamps|Ladders|Bells/u.test(l)).join("\n"));
    expect(named(text)).toHaveLength(1);
  });
});
