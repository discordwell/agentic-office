// A slide of cards joined by arrows, its lines typed again without any anchor, as a script that takes them off leaves
// them: an arrow's line then names neither itself nor the pieces it joins. It is read as the arrow that stands there, by
// its place, with the ends the folder showed, and the save writes what else changed on the slide.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck whose second slide is a row of three cards, an arrow from the first to the second and one on to the third. */
async function row(): Promise<{ file: string; path: string }> {
  const file = written("Beds.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    ['# slide · layout "Title Only"', "title: Beds", "pieces · row · x 0.60 y 1.85 w 12.00 h 1.40", "  - heading: Dig", "  - heading: Rake", "  - heading: Plant", 'arrow from "Dig" to "Rake"', 'arrow from "Rake" to "Plant"', ""].join("\n"),
  );
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return { file, path: slidePath(file, 2) };
}

const joins = (file: string): string[] =>
  [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:(?:st|end)Cxn id="(\d+)"/gu)].map((m) => m[1] ?? "");

it.each([
  ["and the space after each", /\{\w+\} ?/gu],
  ["alone", /\{\w+\}/gu],
] as const)("keeps both arrows where every anchor of the slide is taken off, %s", async (_, anchors) => {
  const { file, path } = await row();
  const [was, ends] = [readFileSync(path, "utf8"), joins(file)];
  expect(ends).toHaveLength(4);
  const [head = "", ...rest] = was.split("\n");
  writeFileSync(path, [head, ...rest.map((l) => l.replace(anchors, ""))].join("\n").replace("Plant", "Sow"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toMatch(/^Saved Beds\.pptx: 1 change written\.$/mu);
  expect(joins(file)).toEqual(ends);
  expect(readFileSync(path, "utf8")).toBe(was.replace("Plant", "Sow"));
});
