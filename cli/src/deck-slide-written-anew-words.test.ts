// A slide deleted and written anew in one save: the words the new slide holds too, its title and notes, are the new
// slide's, not a leftover of the deleted one, and the receipt does not ask to remove them; words only the deleted
// slide held are still named where a part of the file keeps them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("names none of the new slide's own words as the deleted slide's left in the file", async () => {
  const file = written("Fenwort.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const slide = (point: string): string =>
    [
      `# slide · layout "${layout}"`,
      "title: Fenwort carr walk",
      "content:",
      `  ${point}`,
      "notes:",
      "  ask the reeve about the race path.",
      "",
    ].join("\n");
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide("damp hollow below the race"));
  expect((await ao("save", file)).exit).toBe(0);
  rmSync(slidePath(file, 2));
  writeFileSync(join(`${file}.ao`, "slides/02-fenwort.md"), slide("damp hollow below the race, fenced"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/: slide added from layout /u);
  expect(s.text).toMatch(/^Text of the deleted slide 2 still in the saved file: none, in any part\.$/mu);
});
