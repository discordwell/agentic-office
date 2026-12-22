// A new slide's file whose line puts a table, pieces or a table's rows where words alone go: the slide is added, the
// line is named with what to write instead, and the words that name the form are never shown as words.
import { readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ROWS = "  | Leaf mould | Wood chip |\n  | Turned | Raked |";

/** What a save says of a new second slide with these lines, and the slide as the file holds it. */
async function added(name: string, layout: string, ...lines: string[]): Promise<{ said: string; held: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slides = join(`${file}.ao`, "slides");
  writeFileSync(join(slides, "02.md"), [`# slide · layout "${layout}"`, ...lines, ""].join("\n"));
  const s = await ao("save", file);
  expect(s.text).toContain(`slide added from layout "${layout}"`);
  expect(readdirSync(slides)).toHaveLength(2);
  expect(readdirSync(slides)).not.toContain("02.md");
  return { said: s.text, held: await reread(file, 2) };
}

it("says where a table under a new slide's subtitle goes", async () => {
  const { said, held } = await added("Comfrey.pptx", "Title Slide", "title: Comfrey bed", "subtitle: table", ROWS);
  expect(said).toContain("a subtitle holds words alone, not a table: write its words on the subtitle's line");
  expect(said).toContain("`content: table` over the lines under it");
  expect(said).not.toContain("this call takes");
  expect(held).not.toContain("Leaf mould");
});

it("says where pieces under a new slide's subtitle go", async () => {
  const items = ["  - label: Dig", "    text: Two spits deep", "  - label: Rake", "    text: Level"];
  const { said } = await added("Lovage.pptx", "Title Slide", "title: Comfrey bed", "subtitle: pieces · row", ...items);
  expect(said).toContain("a subtitle holds words alone, not pieces: write its words on the subtitle's line");
  expect(said).toContain("`content: pieces · row` over the lines under it");
});

it("says how a table under a new slide's title is written", async () => {
  const { said } = await added("Teasel.pptx", "Title and Content", "title: table", ROWS);
  expect(said).toContain("a title holds words: write `table` with no `title:`");
  expect(said).not.toContain("this call takes");
});

it("names words written over a table's rows on a new slide, which went unsaid", async () => {
  const { said, held } = await added("Orpine.pptx", "Title and Content", "title: Comfrey bed", "content: Compost log", ROWS);
  expect(said).toContain("rows under a placeholder's words are no table");
  expect(said).toContain("write `content: table` over the rows");
  expect(held).not.toContain("Compost log");
  expect(held).not.toContain("Leaf mould");
});
