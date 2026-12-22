// A new slide whose content is cards, figures or steps and that has a text box of its own, a source line under them, is
// written whole in one save, in either line order: the cards take the empty content placeholder's place, so the text
// box is no longer refused for it. Text boxes alone are written too, on a slide made without that placeholder.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const CARDS = "content: pieces · row\n  - stat: 14\n    text: bushels of sloes\n  - stat: 9\n    text: bushels of cobnuts";
const BOX = "text box · x 0.60 y 6.30 w 8.00 h 0.40: Counted at the gate in October.";

/** A new deck saved with a slide of `lines`: the save's lines that say one was not written, and the slide's file. */
async function saved(lines: readonly string[]): Promise<{ refused: string[]; slide: string }> {
  const file = written("Medlars.pptx", new Uint8Array());
  rmSync(file);
  expect(await ao("new", file)).toMatchObject({ exit: 0 });
  const layout = /^- "([^"]+)": title, content · /mu.exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, "title: Two hedges", ...lines, ""].join("\n"));
  const { text } = await ao("save", file);
  return { refused: text.split("\n").filter((l) => l.includes(". Not written: ")), slide: readFileSync(slidePath(file, 2), "utf8") };
}

for (const [order, lines] of [
  ["above", [CARDS, BOX]],
  ["below", [BOX, CARDS]],
] as const)
  it(`writes the text box with the cards ${order} it`, async () => {
    const { refused, slide } = await saved(lines);
    expect(refused).toEqual([]);
    expect(slide).toMatch(/text box · x 0\.60 y 6\.30 [^\n]*: Counted at the gate in October\.$/mu);
    expect(slide).toContain("bushels of cobnuts");
    expect(slide).not.toContain("empty placeholder");
  });

it("writes the text box where nothing takes the content placeholder, and leaves that out", async () => {
  const { refused, slide } = await saved([BOX]);
  expect(refused).toEqual([]);
  expect(slide).toMatch(/text box · x 0\.60 y 6\.30 [^\n]*: Counted at the gate in October\.$/mu);
  expect(slide).not.toMatch(/^\{\w+\} content\b/mu);
});
