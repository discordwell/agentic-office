// A new slide's title or body with a fill or an outline on its line has them with the save that makes the slide, as its
// words' colour, so white words on a dark bar are never white on white between two saves.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function made(lines: string): Promise<{ readonly file: string; readonly said: string }> {
  const file = join(dirname(written("Seed.txt", new Uint8Array())), "Kiln.pptx");
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `# slide · layout "Title and Content"\n${lines}\n`);
  return { file, said: (await ao("save", file)).text };
}
const place = (file: string, type: string): string =>
  (deckPart(file, "/ppt/slides/slide2.xml").match(/<p:sp>.*?<\/p:sp>/gsu) ?? []).find((s) => s.includes(type)) ?? "";

it("gives a new title its fill and a new body its outline with the words", async () => {
  const { file, said } = await made(
    "title · fill 3B2A5A · words FFFFFF: Firing the kiln\ncontent · outline 2 pt 808080:\n- Stack it at noon\n- Open it on the third day",
  );
  expect(said).not.toMatch(/not written|hard to read|hardly read/iu);
  expect(place(file, 'type="title"')).toMatch(/<p:spPr>(?:(?!<\/p:spPr>).)*<a:solidFill><a:srgbClr val="3B2A5A"\/>/su);
  expect(place(file, 'type="title"')).toMatch(/<a:rPr\b[^>]*>\s*<a:solidFill><a:schemeClr val="(?:bg1|lt1)"\/>/u);
  expect(place(file, "Stack it at noon")).toMatch(/<a:ln w="25400"[^>]*><a:solidFill><a:srgbClr val="808080"\/>/u);
});
