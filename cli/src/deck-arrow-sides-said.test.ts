// An arrow between two boxes, led to other sides of the same two: the receipt names the sides, where it said only that the
// arrow now runs from the one box to the other, as it did before.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose second slide holds two boxes, one under the other, and an arrow straight down between them. */
async function boxes(): Promise<{ file: string; path: string }> {
  const file = written("Kiln.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = ["rectangle · x 1.00 y 2.00 w 3.00 h 1.00: Glaze", "rectangle · x 1.00 y 5.00 w 3.00 h 1.00: Fire", 'arrow from "Glaze" bottom to "Fire" top'];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${['# slide · layout "Title Only"', "title: Two firings", ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return { file, path: slidePath(file, 2) };
}

it("says the sides an arrow is led to, which are all that changes where it joins the same boxes", async () => {
  const { file, path } = await boxes();
  writeFileSync(path, readFileSync(path, "utf8").replace(/(arrow from \{\w+\}) bottom to (\{\w+\}) top/u, "$1 left to $2 left"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).toMatch(/is now arrow from \{\w+\} left to \{\w+\} left$/mu);
  expect(readFileSync(path, "utf8")).toMatch(/arrow from \{\w+\} left to \{\w+\} left /u);
});
