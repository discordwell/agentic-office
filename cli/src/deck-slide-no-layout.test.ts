// A new slide whose head line names no layout, `# slide`, takes the deck's layout that holds what its lines name and the
// fewest other places, and the save says which.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function made(lines: readonly string[]) {
  const file = written("Beds.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  return { file, ...(await ao("save", file)) };
}

it.each([
  [["title: Beans"], "Title Only"],
  [["title: Beans", "left:", "- Runner", "right:", "- Broad"], "Two Content"],
])("a new slide that names no layout, with %j, is read as %s", async (lines, layout) => {
  const { file, exit, text } = await made(["# slide", ...lines]);
  expect(exit, text).toBe(0);
  expect(text).toContain(`names no layout: read as \`layout "${layout}"\``);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(`slide 2 · layout "${layout}"`);
});

it("a slide whose lines name no place is refused, with the layouts to choose from", async () => {
  const { exit, text } = await made(["# slide", "rectangle · x 1 y 2 w 3 h 1: Beans"]);
  expect(exit).toBe(1);
  expect(text).toContain("starts with its layout");
});
