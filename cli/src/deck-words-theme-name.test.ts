// A text piece's words and fill set by theme colour names, `words lt1 on accent1`, read back by those names after the
// save, as a wordless shape's `fill accent1` does, so the line stays as written and the next save has nothing to write;
// colours set as hex that no theme colour is read back as hex.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("reads words and a fill set by theme colour names back by those names", async () => {
  const file = written("Tench weirs.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = [
    '# slide · layout "Title Only"',
    "title: Tench weirs",
    "text box · x 1.00 y 2.00 w 4.00 h 1.00: duckweed netted",
    "text box · x 6.00 y 2.00 w 4.00 h 1.00: spawn counted",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${slide.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const colour = (text: string, words: string, words2: string): string =>
    text.replace(`: ${words}\n`, ` · ${words2}: ${words}\n`);
  const set = colour(
    colour(readFileSync(path, "utf8"), "duckweed netted", "words lt1 on accent1"),
    "spawn counted",
    "words F4F1E8 on 3A7D44",
  );
  writeFileSync(path, set);
  const first = await ao("save", file);
  const now = readFileSync(path, "utf8");
  const second = await ao("save", file);
  expect({
    written: first.text.split("\n")[0],
    named: now.includes(" · words lt1 on accent1: duckweed netted\n"),
    hex: now.includes(" · words F4F1E8 on 3A7D44: spawn counted\n"),
    again: second.text.split("\n")[0],
  }).toEqual({
    written: expect.stringMatching(/: 2 changes written\.$/u),
    named: true,
    hex: true,
    again: expect.stringMatching(/^Nothing to save\b/u),
  });
});
