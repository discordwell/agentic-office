// HTML's signs typed among a slide's words are what they show, and a line of dashes typed to part its pieces is no words
// on it: a `<br>` in a cell refused the slide, and the others stood on it.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title Only"',
  "title: Kelp &amp; laver",
  "table",
  "  | Weed | Use |",
  "  | Dulse<br>and laver | &lt;5&nbsp;kg a day |",
  "---",
  "notes: Say &quot;low water&quot; twice.",
];

async function shore(...lines: readonly string[]) {
  const file = written("Shore talk.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), `${lines.join("\n")}\n`);
  return { file, ...(await ao("save", file)) };
}

it("are read as they show", async () => {
  const { file, exit, text } = await shore(...SLIDE);
  expect(exit, text).toBe(0);
  expect(text).toContain("`&amp;` is read as &");
  const xml = deckPart(file, "/ppt/slides/slide2.xml");
  const words = [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]);
  expect(words).toContain("Kelp &amp; laver");
  expect(words).toContain("&lt;5\u00A0kg a day");
  expect(xml).toMatch(/<a:t>Dulse<\/a:t><\/a:r><a:br\b.*?<a:t>and laver<\/a:t>/su);
  expect(words.join(" ")).not.toContain("---");
  expect(await reread(file, 2)).toContain('Say "low water" twice.');
});

it("HTML's tags for bold and italic are the marks of the words between them", async () => {
  const { file, exit, text } = await shore('# slide · layout "Title Only"', "text · x 1 y 3 w 6 h 1: Kelp is <strong>free</strong>", "notes: Say it <em>twice</em>.");
  expect(exit, text).toBe(0);
  expect(await reread(file, 2)).toMatch(/Kelp is \*\*free\*\*[^]*Say it \*twice\*\./u);
});

it("stay words where the deck holds them as words", async () => {
  const { file, exit, text } = await shore('# slide · layout "Title Only"', "title: Write &amp;amp; for an and");
  expect(exit, text).toBe(0);
  edit(file, 2, /for an and/u, (l) => l.replace("for an and", "or &amp; here"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("<a:t>Write &amp;amp; or &amp;amp; here</a:t>");
});
