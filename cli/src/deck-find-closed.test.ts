// ao find on a deck whose folder is closed searches the file's slides itself: words a slide holds are named on that
// slide, never answered as nowhere in the deck.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("finds a slide's words with no folder open, naming the slide", async () => {
  const file = written("Pellmore sorting.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  edit(file, 1, /\} title · /u, (l) => `${l.replace(/: *$/u, "")}: Pellmore sorting`);
  edit(file, 1, /\} subtitle · /u, (l) => `${l.replace(/: *$/u, "")}: the trays open in week 19`);
  expect((await ao("save", file)).exit).toBe(0);
  expect((await ao("close", file)).exit).toBe(0);
  const found = await ao("find", file, "week 19");
  expect(found.text).not.toMatch(/is nowhere/u);
  expect(found.text).toMatch(/^- slide 1 \(\S+\): "the trays open in week 19"$/mu);
  const none = await ao("find", file, "shelf ladder");
  expect(none.text).toMatch(/^"shelf ladder" is nowhere in Pellmore sorting\.pptx: /u);
});
